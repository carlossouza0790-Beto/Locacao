VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form ToolsSearch 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sistema de Pesquisa. "
   ClientHeight    =   5190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8415
   Icon            =   "Tools_Search.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5190
   ScaleWidth      =   8415
   Begin MSComctlLib.ImageList imaIcons 
      Left            =   7320
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":0D26
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":1042
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":135E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":17BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":1AD6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":1F32
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame fraPesquisa 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   3975
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   8415
      Begin MSComctlLib.ListView ListViewPesquisa 
         Height          =   3375
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   5415
         _ExtentX        =   9551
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
         NumItems        =   0
      End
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
         TabIndex        =   0
         Text            =   "Digite aqui o que deseja pesquisar..."
         Top             =   3600
         Width           =   5415
      End
      Begin VB.Frame fraPesquisa 
         Caption         =   "Procurar Em ?"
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
         Height          =   855
         Index           =   2
         Left            =   5640
         TabIndex        =   6
         Top             =   2445
         Width           =   2655
         Begin VB.OptionButton optEm 
            Caption         =   "&Apenas no Início"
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
            Index           =   1
            Left            =   120
            TabIndex        =   8
            Top             =   480
            Value           =   -1  'True
            Width           =   2055
         End
         Begin VB.OptionButton optEm 
            Caption         =   "&Qualquer parte"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   7
            Top             =   240
            Width           =   1935
         End
      End
      Begin VB.Frame fraPesquisa 
         Caption         =   "Procurar Por ?"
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
         Height          =   855
         Index           =   1
         Left            =   5640
         TabIndex        =   4
         Top             =   240
         Width           =   2655
         Begin VB.ComboBox comPesquisa 
            Height          =   315
            Left            =   120
            TabIndex        =   5
            ToolTipText     =   "Campo do arquivo."
            Top             =   360
            Width           =   2415
         End
      End
      Begin VB.Frame fraPesquisa 
         BackColor       =   &H00C0C0C0&
         Caption         =   "O que Ver ?"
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
         Height          =   1335
         Index           =   3
         Left            =   5640
         TabIndex        =   2
         Top             =   1080
         Width           =   2655
         Begin VB.ListBox lisPesquisa 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   3
            ToolTipText     =   "Lista com todos os campos da tabela de Clientes..."
            Top             =   240
            Width           =   2415
         End
      End
      Begin MSComCtl2.Animation AnimationVideo 
         Height          =   615
         Left            =   5640
         TabIndex        =   10
         Top             =   3315
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   1085
         _Version        =   393216
         Center          =   -1  'True
         FullWidth       =   177
         FullHeight      =   41
      End
   End
   Begin MSComctlLib.StatusBar statStatus 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   4815
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tools_Search.frx":2D86
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Ocorrências.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
            Picture         =   "Tools_Search.frx":3662
            Object.ToolTipText     =   "Tabela em processo de consulta..."
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tools_Search.frx":3F3E
            Object.ToolTipText     =   "Ocorrência atual. / Quantidade de Ocorrências."
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Search.frx":425A
            Object.ToolTipText     =   "Quantidade Ocorrência..."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   8415
      _ExtentX        =   14843
      _ExtentY        =   1482
      ButtonWidth     =   1535
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaIcons"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para a primeira Ocorrência.  [Page Up]"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPrevious"
            Object.ToolTipText     =   "Navega para a Ocorrência anterior.  [Home]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Ocorrência.  [End]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para a última Ocorrência.  [Page Down]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Atualizar"
            Key             =   "keyUpdate"
            Object.ToolTipText     =   "Novo processo de pesquisa.  [F8]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Escolhido"
            Key             =   "keyChoose"
            Object.ToolTipText     =   "Aceita o item escolhido na grade.  [Enter]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Sistema de Pesquisa.  [ESC]"
            ImageIndex      =   6
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "ToolsSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstFerPesquisa As New ADODB.Recordset
Dim Fld As ADODB.Field

Dim SqlViewFerPesquisa As String

Dim ViewOrder As String
Dim ViewFields As String
Dim ViewTable As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim LiToSearchID As ListItem

Dim pOrder As Integer
Dim FieldKey As Integer
Dim pChangerOrder As Boolean
Dim xNumberList As Integer
Dim xWhatFields As Integer
Dim arrayFields() As Integer
Dim InstrucaoFind As String
Dim KeyFind As String
Dim CaracterSendKey As String
Dim ContaLinha As Integer
Dim lFilter As Boolean
Dim FlagControl As Boolean
Dim FlagFilter As Boolean

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SLoadList()
        Dim BB As Integer
        
        lisPesquisa.Clear
        For BB = 0 To rstFerPesquisa.Fields.Count - 1
           lisPesquisa.AddItem rstFerPesquisa.Fields(BB).Name
        Next
        Let KeyFind = rstFerPesquisa.Fields(0).Name
End Sub

Private Sub SLoadCombo()
        Dim BB As Integer
        Dim sExisting As String
        
        Let sExisting = comPesquisa.Text
        comPesquisa.Clear
        For BB = 0 To rstFerPesquisa.Fields.Count - 1
            comPesquisa.AddItem rstFerPesquisa.Fields(BB).Name
        Next
        If Trim(sExisting) <> vbNullString Then
           comPesquisa.Text = sExisting
        Else
           comPesquisa.ListIndex = comPesquisa.ListCount - 1
        End If
End Sub

Private Sub SOpenTable()
        'on error GoTo GoSOpenTable
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                        If Trim(SqlViewFerPesquisa) <> vbNullString Then
                           Set rstFerPesquisa = CreateObject("ADODB.RecordSet")
                           Set rstFerPesquisa.ActiveConnection = CnnConexao
                           rstFerPesquisa.Open SqlViewFerPesquisa, , adOpenKeyset, adCmdTable
                           statStatus.Panels(3).Text = rstFerPesquisa.RecordCount
                        Else
                           Let lResearchTables = False
                        End If
        
        S_EndOFMessage
                 
        Exit Sub
        
GoSOpenTable:
         Let lResearchTables = False
         Unload Me
End Sub

Private Sub SItChose()
        If rstFerPesquisa.RecordCount > 0 Then SToLoad Trim(Mid$((ListViewPesquisa.SelectedItem.Key), 4, Len(ListViewPesquisa.SelectedItem.Key) - 3))
End Sub

Private Sub SSetFiles(aValue As String)
        S_Message "Setando a view de abertura da tabela..."
                        Select Case aValue
                               Case "Normal"
                                    Select Case UCase(pToSearchGenerality(1))
                                             Case "CADASTRO_COMPONENTES": Let SqlViewFerPesquisa = "Search_ComponentesDefault"
                                             Case "CADASTRO_CLIENTES": Let SqlViewFerPesquisa = "Search_ClientesDefault"
                                             Case "CADASTRO_REPRESENTANTE": Let SqlViewFerPesquisa = "Search_RepresentanteDefault"
                                             Case "CADASTRO_PRODUTOS": Let SqlViewFerPesquisa = "Search_ProdutosDefault"
                                             Case "CADASTRO_TRANSPORTADORA": Let SqlViewFerPesquisa = "Search_TransportadoraDefault"
                                             Case "CADASTRO_BANCOS": Let SqlViewFerPesquisa = "Search_BancosDefault"
                                             Case "CADASTRO_FORNECEDOR": Let SqlViewFerPesquisa = "Search_FornecedorDefault"
                                             Case "CADASTRO_GRUPOS": Let SqlViewFerPesquisa = "Search_GruposDefault"
                                             Case "CADASTRO_EMPRESAS": Let SqlViewFerPesquisa = "Search_EmpresasDefault"
                                             Case "FINANCEIRO_FINANCASAPAGAR": Let SqlViewFerPesquisa = "Search_FinancasDefaultAPagar"
                                             Case "FINANCEIRO_FINANCASARECEBER": Let SqlViewFerPesquisa = "Search_FinancasDefaultAReceber"
                                             Case "EVENTO_ORCAMENTO": Let SqlViewFerPesquisa = "Search_EventoOrcamentoDefault"
                                    End Select
                               Case "Padrao"
                                     Select Case UCase(pToSearchGenerality(1))
                                              Case "CADASTRO_COMPONENTES": Let SqlViewFerPesquisa = "Search_ComponentesResume"
                                              Case "CADASTRO_CLIENTES": Let SqlViewFerPesquisa = "Search_ClientesResume"
                                              Case "CADASTRO_REPRESENTANTE": Let SqlViewFerPesquisa = "Search_RepresentanteResume"
                                              Case "CADASTRO_PRODUTOS": Let SqlViewFerPesquisa = "Search_ProdutosResume"
                                              Case "CADASTRO_TRANSPORTADORA": Let SqlViewFerPesquisa = "Search_TransportadoraResume"
                                              Case "CADASTRO_BANCOS": Let SqlViewFerPesquisa = "Search_BancosResume"
                                              Case "CADASTRO_FORNECEDOR": Let SqlViewFerPesquisa = "Search_FornecedorResume"
                                              Case "CADASTRO_GRUPOS": Let SqlViewFerPesquisa = "Search_GruposResume"
                                              Case "CADASTRO_EMPRESAS": Let SqlViewFerPesquisa = "Search_EmpresasResume"
                                              Case "FINANCEIRO_FINANCASAPAGAR": Let SqlViewFerPesquisa = "Search_FinancasResumeAPagar"
                                              Case "FINANCEIRO_FINANCASARECEBER": Let SqlViewFerPesquisa = "Search_FinancasResumeAReceber"
                                              Case "EVENTO_ORCAMENTO": Let SqlViewFerPesquisa = "Search_EventoOrcamentoResume"
                                     End Select
                        End Select
                        statStatus.Panels(2).Text = "Consultando " & pToSearchGenerality(1) & "..."
        
        If UCase(pToSearchGenerality(1)) = "FINANCEIRO_FINANCASAPAGAR" Or UCase(pToSearchGenerality(1)) = "FINANCEIRO_FINANCASARECEBER" Then
           lResearchTables = F_ResearchTables("Financeiro_Financas")
        Else
           lResearchTables = F_ResearchTables(pToSearchGenerality(1))
        End If
        If lResearchTables Then SOpenTable
End Sub

Private Sub SToLoadStandard()
           If IniToEnvironmentTratamentoDeErros Then
              'on error GoTo 0
           Else
               'on error GoTo errGoSToLoad
           End If

        Dim i As Integer
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                        With rstFerPesquisa
                               ListViewPesquisa.ColumnHeaders.Clear
                               ListViewPesquisa.ListItems.Clear
                               For i = 0 To rstFerPesquisa.Fields.Count - 1
                                    If i = 0 Then
                                      ListViewPesquisa.ColumnHeaders.Add , , .Fields(i).Name, 0
                                   Else
                                      ListViewPesquisa.ColumnHeaders.Add , , .Fields(i).Name, .Fields(i).DefinedSize * 120
                                    End If
                               Next
                               ListViewPesquisa.SortKey = i - 1
                               'ListViewPesquisa.SortOrder = lvwAscending
                                
                               S_Message "Carga de registro..."
                                               If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                               S_FindComboBox Me, .Fields(0).Name, lisPesquisa
                                               Do While Not rstFerPesquisa.EOF
                                                            Let CountForBar = CountForBar + 1
                                                            Set LiToSearchID = ListViewPesquisa.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                                            For i = 1 To .Fields.Count - 1
                                                                 LiToSearchID.SubItems(i) = IIf(IsNull(.Fields(i)), vbNullString, .Fields(i))
                                                                 S_FindComboBox Me, .Fields(i).Name, lisPesquisa
                                                            Next
                                   
                                                           .MoveNext
                                               Loop
                      End With
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToLastRegister()
         'If F_MoveRegister(rstFerPesquisa, MOVE_LAST, Me) Then SToLoadStandard
End Sub
                   
Private Sub SToNextRegister()
         'If F_MoveRegister(rstFerPesquisa, MOVE_NEXT, Me) Then SToLoad
End Sub
                    
Private Sub SToPreviousRegister()
         'If F_MoveRegister(rstFerPesquisa, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
         'If F_MoveRegister(rstFerPesquisa, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        'on error GoTo GoSToSearch
        DoEvents
        
        S_Message "Estabelecendo sentença de pesquisa..."
                        If pToSearchGenerality(2) = "EventoOrcamento" Then
                           If Left$(comPesquisa.Text, 2) = "ID" Then
                              Let SqlViewFerPesquisa = "SELECT Evento_Orcamento.ID_Orcamento, Evento_Orcamento.ID_Orcamento as Codigo, Evento_Orcamento.Contrato, Cadastro_Clientes.Nome, Cadastro_Obras.Obra " & _
                                                                "FROM (Evento_Orcamento INNER JOIN Cadastro_Clientes ON Evento_Orcamento.ID_Cliente = Cadastro_Clientes.ID_Cliente) INNER JOIN Cadastro_Obras ON Evento_Orcamento.ID_Obra = Cadastro_Obras.ID_Obras " & _
                                                                "Where (((Evento_Orcamento.ID_Orcamento)=" & IIf(Trim(txtBusca.Text) = vbNullString, 0, txtBusca.Text) & ") And ((Evento_Orcamento.FlagExclusao) = False)) " & _
                                                                "ORDER BY Cadastro_Clientes.Nome, Cadastro_Obras.Obra"
                           Else
                                Dim AxFiltro As String
                                Dim AxSelect As String
                                If optEm(0).Value Then
                                    Let AxFiltro = " Like '%" & UCase(txtBusca.Text) & "%'"
                                Else
                                    Let AxFiltro = " like '" & UCase(txtBusca.Text) & "%'"
                                End If
                                Select Case comPesquisa.Text
                                       Case "Nome": AxSelect = "Cadastro_Clientes"
                                       Case "Obra": AxSelect = "Cadastro_Obras"
                                       Case "Contrato": AxSelect = "Evento_Orcamento"
                                End Select
        
                                Let SqlViewFerPesquisa = "SELECT Evento_Orcamento.ID_Orcamento, Evento_Orcamento.ID_Orcamento as Codigo, Evento_Orcamento.Contrato, Cadastro_Clientes.Nome, Cadastro_Obras.Obra " & _
                                                                  "FROM (Evento_Orcamento INNER JOIN Cadastro_Clientes ON Evento_Orcamento.ID_Cliente = Cadastro_Clientes.ID_Cliente) INNER JOIN Cadastro_Obras ON Evento_Orcamento.ID_Obra = Cadastro_Obras.ID_Obras " & _
                                                                  "Where (((" & AxSelect & "." & comPesquisa.Text & ") " & AxFiltro & ") And ((Evento_Orcamento.FlagExclusao) = False)) " & _
                                                                  "ORDER BY Cadastro_Clientes.Nome, Cadastro_Obras.Obra"
                           End If
        
                        Else
                            Let SqlViewFerPesquisa = "Select "
                            Let ViewTable = " From " & pToSearchGenerality(1) & _
                                                  " Where " & pToSearchGenerality(1) & ".FlagExclusao=False"
                            Let ViewFields = vbNullString
            
                            If Trim(txtBusca.Text) = vbNullString Or txtBusca.Text = "Digite aqui o que deseja pesquisar..." Then
                               lFilter = False
                            Else
                                If optEm(0).Value Then
                                   Let ViewTable = " From " & pToSearchGenerality(1) & _
                                                         " Where " & pToSearchGenerality(1) & ".FlagExclusao=False" & _
                                                         " And " & comPesquisa.Text & " Like '%" & UCase(txtBusca.Text) & "%'"
                                Else
                                   Let ViewTable = " From " & pToSearchGenerality(1) & _
                                                         " Where " & pToSearchGenerality(1) & ".FlagExclusao=False" & _
                                                         " And " & comPesquisa.Text & " like '" & UCase(txtBusca.Text) & "%'"
                                End If
                                lFilter = True
                            End If
            
                            If Not pChangerOrder Then
                               Let ViewOrder = " Order by " & pToSearchGenerality(1) & "." & comPesquisa.Text
                            End If
        
                            Let xNumberList = 0
                            Let xWhatFields = 0
                            For xNumberList = 0 To lisPesquisa.ListCount - 1
                                If lisPesquisa.List(xNumberList) = KeyFind Or lisPesquisa.List(xNumberList) = comPesquisa.Text Then
                                   lisPesquisa.Selected(xNumberList) = True
                                End If
                                
                                If lisPesquisa.Selected(xNumberList) Then
                                   Let ViewFields = ViewFields & IIf(xWhatFields > 0, ",", vbNullString) & pToSearchGenerality(1) & "." & lisPesquisa.List(xNumberList)
                                   Let xWhatFields = xWhatFields + 1
                                End If
                            Next
                              
                            Let SqlViewFerPesquisa = SqlViewFerPesquisa & ViewFields & ViewTable & ViewOrder
                        End If
                        rstFerPesquisa.Close
        
                        pToSearchGenerality(3) = "No"
                        SOpenTable
                        
                        SLoadCombo
                        statStatus.Panels(4).Text = rstFerPesquisa.RecordCount
                        SToLoadStandard
        
GoSToSearch:
        S_EndOFMessage
        Exit Sub
End Sub

Private Sub SToLoad(aID As Integer)
        ToolsSearch.Hide
        
        With rstFerPesquisa
                If .RecordCount > 0 Then .MoveFirst
                .Find KeyFind & "=" & aID
                If .EOF Then GoTo GoSToLoad
        
'                Select Case UCase(pToSearchGenerality(2))
'                         Case "CADASTROCOMPONENTES": CadastroComponentes.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROCLIENTES": CadastroClientes.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROREPRESENTANTE": CadastroRepresentante.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROPRODUTOS": CadastroProdutos.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROTRANSPORTADORA": CadastroTransportadora.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROFORNECEDOR": CadastroFornecedor.txtAutomatico.Text = .Fields(0)
'                         Case "CADASTROEMPRESAS": CadastroEmpresas.txtAutomatico.Text = .Fields(0)
'                         Case "FINANCEIROCONTAS": FinanceiroContas.txtAutomaticoGrade.Text = .Fields(1)
'                         Case "EVENTOORCAMENTO": EventoOrcamento.txtAutomatico.Text = .Fields(0)
'                End Select
        End With
        
GoSToLoad:
        S_EndOFMessage
        Unload ToolsSearch
End Sub

Private Sub comPesquisa_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
        comPesquisa.BackColor = IniColorGoFocus
End Sub

Private Sub comPesquisa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBusca.SetFocus
End Sub

Private Sub comPesquisa_LostFocus()
        comPesquisa.BackColor = IniColorLostFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF5: If statStatus.Panels(1).Enabled Then SToSearch
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                         If FlagControl Then
                            ListViewPesquisa.SetFocus
                            Let FlagControl = False
                         Else
                            txtBusca.SetFocus
                            Let FlagControl = True
                         End If
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        ' 1 - parametro que indica a tabela
        ' 2 - parametro que indica o formulario que esta o controle que chamou a pesquisa
        ' 3 - parametro que indica o controle e se tem alguma informação e passada a pesquisa
        S_Message "Inicializando janela de pesquisa geral..."
                        S_CenterFormsSon HBSLoc, ToolsSearch, 800
                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                        Show
        
        S_Message "Configurar acessos..."
                        Let FlagControl = True
                        Let FlagFilter = IIf(pToSearchGenerality(3) = "Yes", True, False)
                        SSetFiles "Normal"
        
        S_Message "Carregando estrutura para pesquisa..."
                        Let pChangerOrder = False
                        
                        If lResearchTables Then
                           SLoadList
                           rstFerPesquisa.Close
                           SSetFiles "Padrao"
                           SLoadCombo
                           SToLoadStandard
                        Else
                           'S_ButtonOnOff Me, ToolBarMenu, lResearchTables
                        End If
        
                        ToolBarMenu.Buttons(7).Enabled = False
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
        'on error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If lResearchTables Then
           rstFerPesquisa.Close
           Set rstFerPesquisa = Nothing
        End If
End Sub

Private Sub ListViewPesquisa_Click()
        ToolBarMenu.Buttons(7).Enabled = True
End Sub

Private Sub ListViewPesquisa_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewPesquisa, ColumnHeader.Index - 1
End Sub

Private Sub ListViewPesquisa_DblClick()
        If rstFerPesquisa.RecordCount > 0 Then SToLoad Trim(Mid$((ListViewPesquisa.SelectedItem.Key), 4, Len(ListViewPesquisa.SelectedItem.Key) - 3))
End Sub

Private Sub ListViewPesquisa_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             ToolBarMenu.Buttons(7).Enabled = True
             SToLoad Trim(Mid$((ListViewPesquisa.SelectedItem.Key), 4, Len(ListViewPesquisa.SelectedItem.Key) - 3))
          End If
End Sub

Private Sub ListViewPesquisa_LostFocus()
        ToolBarMenu.Buttons(7).Enabled = False
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyUpdate": SToSearch
               Case "keyCloose": SItChose
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub txtBusca_Change()
        If Trim(comPesquisa.Text) = vbNullString Then
           S_ErroBox "Campo Vazio...", "O Campo de escolha do campo a iniciar busca está vazio.  Este campo vazio impede de iniciar qualquer pesquisa.", "Validação de Campo - Combo de Pesquisa."
           comPesquisa.SetFocus
           Exit Sub
        End If
           
        SToSearch
End Sub

Private Sub txtBusca_GotFocus()
        txtBusca.SelLength = txtBusca.MaxLength
        txtBusca.BackColor = IniColorGoFocus
End Sub

Private Sub txtBusca_LostFocus()
        txtBusca.BackColor = IniColorLostFocus
End Sub
