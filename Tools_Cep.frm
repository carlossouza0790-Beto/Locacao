VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form ToolsCep 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de CEPs"
   ClientHeight    =   6285
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   10560
   Begin VB.TextBox txtBusca 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      MaxLength       =   50
      TabIndex        =   7
      Text            =   "Digite aqui o que deseja pesquisar..."
      ToolTipText     =   "Ao digitar o Sistema de Pesquisa vai localizando a que satisfaz a condição."
      Top             =   5820
      Width           =   5175
   End
   Begin prjmcpbar.mcpbar mcpbarProgress 
      Height          =   255
      Left            =   5400
      Top             =   5880
      Visible         =   0   'False
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   450
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Value           =   1
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   840
      ScaleHeight     =   315
      ScaleWidth      =   795
      TabIndex        =   6
      Top             =   840
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Height          =   4695
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   10455
      Begin VB.TextBox txtIDTipoMoeda 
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
         Height          =   360
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   2
         Top             =   1680
         Visible         =   0   'False
         Width           =   375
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
         TabIndex        =   1
         Top             =   2280
         Visible         =   0   'False
         Width           =   495
      End
      Begin MSComctlLib.ListView ListViewCep 
         Height          =   4335
         Left            =   720
         TabIndex        =   3
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   240
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   7646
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
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Tools_Cep.frx":0000
         Top             =   240
         Width           =   480
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   10560
      _ExtentX        =   18627
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Tools_Cep.frx":030A
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   495
      Index           =   0
      Left            =   9000
      TabIndex        =   5
      ToolTipText     =   "Sair da janela de configuração de registro."
      Top             =   5760
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   873
      Caption         =   "&Sair >>"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   14215660
   End
End
Attribute VB_Name = "ToolsCep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VersaoWin As String
Dim rstCep As New ADODB.Recordset
Dim cmdCep As New ADODB.Command
Dim LiCepID As ListItem
Dim CountUniqueID As Long
Dim CountControl As Integer

Private myWhoParameters As Variant
Private myWhoFormulario As Variant
Private myWhoAdress As Variant

Public Property Let PassVarWhoParameters(ByVal vNewValue As Variant)
       myWhoParameters = vNewValue
End Property

Public Property Let PassVarWhoFormulario(ByVal vNewValue As Variant)
       myWhoFormulario = vNewValue
End Property

Public Property Let PassVarWhoAdress(ByVal vNewValue As Variant)
       myWhoAdress = vNewValue
End Property

Private Sub SEscolhido(argIndex As Long)
        With ListViewCep
            Select Case myWhoAdress
                   Case "normal"
                        Select Case myWhoFormulario
                               Case "FinanceiroFornecedor"
                                    Cadastro_Fornecedor.MasCep.Mask = vbNullString
                                    Cadastro_Fornecedor.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    Cadastro_Fornecedor.MasCep.Mask = cMaskCep
                                    Cadastro_Fornecedor.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    Cadastro_Fornecedor.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    Cadastro_Fornecedor.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    Cadastro_Fornecedor.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                               Case "VendasClientes"
                                    VendasClientes.MasCep.Mask = vbNullString
                                    VendasClientes.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasClientes.MasCep.Mask = cMaskCep
                                    VendasClientes.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasClientes.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasClientes.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasClientes.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                               Case "Empresas"
                                    Cadastro_Empresas.MasCep.Mask = vbNullString
                                    Cadastro_Empresas.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    Cadastro_Empresas.MasCep.Mask = cMaskCep
                                    Cadastro_Empresas.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    Cadastro_Empresas.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    Cadastro_Empresas.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    Cadastro_Empresas.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                               Case "VendasProdutoLocalEstoque"
                                    VendasProdutoLocalEstoque.MasCep.Mask = vbNullString
                                    VendasProdutoLocalEstoque.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasProdutoLocalEstoque.MasCep.Mask = cMaskCep
                                    VendasProdutoLocalEstoque.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasProdutoLocalEstoque.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasProdutoLocalEstoque.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasProdutoLocalEstoque.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                               Case "VendasObra"
                                    VendasObra.MasCep.Mask = vbNullString
                                    VendasObra.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasObra.MasCep.Mask = cMaskCep
                                    VendasObra.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasObra.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasObra.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasObra.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                               Case "VendasTransportadora"
                                    VendasTransportadora.MasCep.Mask = vbNullString
                                    VendasTransportadora.MasCep.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasTransportadora.MasCep.Mask = cMaskCep
                                    VendasTransportadora.txtEndereco.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasTransportadora.txtBairro.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasTransportadora.txtCidade.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasTransportadora.txtEstado.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                        End Select
                   Case "cobrança"
                        Select Case myWhoFormulario
                              
                               Case "VendasClientes"
                                    VendasClientes.masCepCobranca.Mask = vbNullString
                                    VendasClientes.masCepCobranca.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasClientes.masCepCobranca.Mask = cMaskCep
                                    VendasClientes.txtEnderecoCobranca.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasClientes.txtBairroCobranca.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasClientes.txtCidadeCobranca.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasClientes.txtEstadoCobranca.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                                    VendasClientes.LabelCepCobranca.Visible = False
                              
                               Case "VendasObra"
                                    VendasObra.masCepCobranca.Mask = vbNullString
                                    VendasObra.masCepCobranca.Text = Format(.ListItems.Item(argIndex).ListSubItems(1).Text, "@@@@@-@@@")
                                    VendasObra.masCepCobranca.Mask = cMaskCep
                                    VendasObra.txtEnderecoCobranca.Text = .ListItems.Item(argIndex).ListSubItems(2).Text
                                    VendasObra.txtBairroCobranca.Text = .ListItems.Item(argIndex).ListSubItems(5).Text
                                    VendasObra.txtCidadeCobranca.Text = .ListItems.Item(argIndex).ListSubItems(4).Text
                                    VendasObra.txtEstadoCobranca.Text = .ListItems.Item(argIndex).ListSubItems(3).Text
                                    VendasObra.LabelCepCobranca.Visible = False
                        End Select
            End Select
        End With
        
        
        SToExit
End Sub

Private Sub SLoadGrid()
        With rstCep
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                mcpbarProgress.Max = .RecordCount
                mcpbarProgress.Min = 1
                mcpbarProgress.Visible = True
                Let CountUniqueID = 0
                
                ListViewCep.ListItems.Clear
                Do While Not .EOF
                         Let CountUniqueID = CountUniqueID + 1
                         Set LiCepID = ToolsCep.ListViewCep.ListItems.Add(, "ID" & CStr(CountUniqueID), CountUniqueID)
                         LiCepID.SubItems(1) = IIf(IsNull(!CodigoPostal), vbNullString, !CodigoPostal)
                         LiCepID.SubItems(2) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                         LiCepID.SubItems(3) = IIf(IsNull(!Sigla), vbNullString, !Sigla)
                         LiCepID.SubItems(4) = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                         LiCepID.SubItems(5) = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                         .MoveNext
                         mcpbarProgress.Value = CountUniqueID
                 Loop
              End If
          
              mcpbarProgress.Visible = False
          End With
          ListViewCep.SetFocus
          S_ListViewColor Me, ListViewCep, PictureBg
          
          txtBusca.SetFocus
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                    Let CountControl = CountControl + 1
                    Select Case CountControl
                           Case 0: txtBusca.SetFocus
                           Case 1: ListViewCep.SetFocus
                           Case Else
                                Let CountControl = 0
                                txtBusca.SetFocus
                    End Select
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela Consulta de CEPs..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Consulta ao Código de Endereçamento Postal.", "CEP.", False, False
                  Show
                  
       S_Message "Conectando ao banco de dados"
                 If Not F_ResearchTables("SystemTabela_Cep") Then Exit Sub
                 If Trim(myWhoParameters) = vbNullString Then Exit Sub
       
       S_Message "Montando a grade..."
                 With ToolsCep.ListViewCep
                      .ColumnHeaders.Clear
                      .ListItems.Clear
                      .ColumnHeaders.Add , , "ID", 0
                      .ColumnHeaders.Add , , "Cep", 1100, lvwColumnLeft
                      .ColumnHeaders.Add , , "Endereço", 3400, lvwColumnLeft
                      .ColumnHeaders.Add , , "UF", 600, lvwColumnLeft
                      .ColumnHeaders.Add , , "Cidade", 2000, lvwColumnLeft
                      .ColumnHeaders.Add , , "Bairro", 2000, lvwColumnLeft
                 End With
                 
       S_Message "Consultando Ceps..."
                Set cmdCep.ActiveConnection = CnnConexao
                    cmdCep.CommandText = "SPSystem_ReturnCep"
                Set rstCep = cmdCep.Execute(, Array(myWhoParameters), adCmdStoredProc)
                SLoadGrid
                
        S_EndOFMessage
        Exit Sub
        
errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        rstCep.Close
        Set rstCep = Nothing
        Set cmdCep = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewCep_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewCep, ColumnHeader.Index - 1
End Sub

Private Sub ListViewCep_DblClick()
        If rstCep.RecordCount > 0 Then
           SEscolhido Trim(Mid$((ListViewCep.SelectedItem.Key), 4, Len(ListViewCep.SelectedItem.Key) - 3))
        End If
End Sub

Private Sub ListViewCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SEscolhido ListViewCep.SelectedItem.Index
        End If
End Sub

Private Sub mcroundbutton_Click(Index As Integer)
        SToExit
End Sub

Private Sub txtBusca_Change()
        If txtBusca.Text <> vbNullString Then
           Set rstCep = F_FilterFieldsRST(rstCep, "Endereco Like '" & txtBusca.Text & "%'")
        Else
           rstCep.Filter = adFilterNone
        End If
        SLoadGrid
End Sub

Private Sub txtBusca_GotFocus()
        With txtBusca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBusca_LostFocus()
        txtBusca.BackColor = IniColorLostFocus
End Sub


