VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form VendasProdutosFaixas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Preços"
   ClientHeight    =   6825
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11145
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   11145
   Begin prjmcpbar.mcpbar mcpbarProgress 
      Height          =   255
      Left            =   0
      Top             =   6520
      Visible         =   0   'False
      Width           =   9015
      _ExtentX        =   15901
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
   Begin VB.Frame FrameProdutoPromocao 
      Height          =   5415
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   960
      Width           =   9855
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9360
         Picture         =   "Vendas_ProdutosFaixas.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   240
         Width           =   375
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0080FF80&
         Height          =   375
         Left            =   720
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   17
         Top             =   600
         Width           =   975
      End
      Begin VB.TextBox vrtIDFaixa 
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
         TabIndex        =   16
         Top             =   960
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
         Left            =   120
         MaxLength       =   20
         TabIndex        =   15
         Top             =   1320
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtFaixa 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   14
         ToolTipText     =   "Informe o número da faixa."
         Top             =   600
         Width           =   1935
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   8980
         Picture         =   "Vendas_ProdutosFaixas.frx":23D2
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   2280
         MaxLength       =   12
         TabIndex        =   12
         ToolTipText     =   "Informe o valor da faixa."
         Top             =   960
         Width           =   1935
      End
      Begin SimpleCombo.Combo comboProduto 
         Height          =   315
         Left            =   2280
         TabIndex        =   18
         ToolTipText     =   "Informe o equipamento."
         Top             =   240
         Width           =   6710
         _ExtentX        =   11827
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
      Begin MSComctlLib.ListView ListViewFaixas 
         Height          =   4695
         Left            =   4320
         TabIndex        =   19
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   600
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   8281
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
         NumItems        =   0
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Vendas_ProdutosFaixas.frx":40CC
         Top             =   240
         Width           =   480
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamento:"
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
         Index           =   3
         Left            =   720
         TabIndex        =   22
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   240
         Width           =   1440
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Faixa:"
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
         Left            =   1620
         TabIndex        =   21
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   600
         Width           =   540
      End
      Begin VB.Label labProdutosEmDesconto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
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
         Index           =   4
         Left            =   1635
         TabIndex        =   20
         ToolTipText     =   "Informe a data Inicial e Final a promoção."
         Top             =   960
         Width           =   525
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   10080
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   0
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   1
         ToolTipText     =   "Ir para o próximo Classificação Fiscal."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_ProdutosFaixas.frx":43D6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   2
         ToolTipText     =   "Ir para a último Classificação Fiscal."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_ProdutosFaixas.frx":5028
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":5C7A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":B89C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Exclusão do Classificação Fiscal."
         Top             =   2880
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":C6EE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um Classificação Fiscal."
         Top             =   3480
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":E828
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Incluir uma novo Classificação Fiscal."
         Top             =   4200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":EC7A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Ir para a primeiro Classificação Fiscal."
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_ProdutosFaixas.frx":14F20
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Voltar para o Classificação Fiscal anterior."
         Top             =   600
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   873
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
         Picture         =   "Vendas_ProdutosFaixas.frx":15B72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Sair do cadastro de Classificação Fiscal."
         Top             =   4800
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_ProdutosFaixas.frx":167C4
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11145
      _ExtentX        =   19659
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Vendas_ProdutosFaixas.frx":16C16
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   9000
      TabIndex        =   25
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6480
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10560
      TabIndex        =   24
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Vendas_ProdutosFaixas.frx":1956C
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   11640
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
End
Attribute VB_Name = "VendasProdutosFaixas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim rstFaixa As New ADODB.Recordset
Dim SqlViewFaixa As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiFaixaID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SCombo()
        S_Message "Carregando produtos..."
                  Dim rstProduto As New ADODB.Recordset
                  Dim cmdProduto As New ADODB.Command
                  
                  Set cmdProduto.ActiveConnection = CnnConexao
                      cmdProduto.CommandText = IIf(IniToShowComboCode, "SPReturn_VendasCadastroProdutos_Code", "SPReturn_VendasCadastroProdutos")
                  Set rstProduto = cmdProduto.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstProduto
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstProduto = Nothing
                       Set cmdProduto = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstFaixa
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
        With ToolsReport
            .PassVarWhoTable = "FaixaEquipamento"
            .PassVarWhoOrder = "Codigo|DescricaoResumida"
            .PassVarWhoTitule = "Relatório de Faixa do Equipamento"
            .PassVarWhoCheck = "Selecione aqui todos os Equipamentos"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPReturn_VendasCadastroProdutos_Code", "SPReturn_VendasCadastroProdutos")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Produto"
            .Show
        End With
End Sub

Private Sub SViewFaixa()
        Dim Criterio As String

        Let Criterio = "ID_Faixa=" & Trim(Mid((ListViewFaixas.SelectedItem.Key), 4, Len(ListViewFaixas.SelectedItem.Key) - 3))

        With rstFaixa
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewFaixas()
        S_Message "Carregando Consulta..."
                  Dim rstListViewFaixas As New ADODB.Recordset
                  Dim cmdListViewFaixas As New ADODB.Command

                  Set cmdListViewFaixas.ActiveConnection = CnnConexao
                      cmdListViewFaixas.CommandText = "SPVendas_ReturnProdutosFaixas"
                  Set rstListViewFaixas = cmdListViewFaixas.Execute(, Array(comboProduto.ID, EmpresaID), adCmdStoredProc)

        S_Message "Cria o cabecalho..."
                    With ListViewFaixas
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Faixa", 1000, lvwColumnRight
                           .ColumnHeaders.Add , , "Valor", 1300, lvwColumnRight
                     End With

        S_Message "Carga de registro..."
                  With rstListViewFaixas
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiFaixaID = ListViewFaixas.ListItems.Add(, "ID" & Str(!ID_Faixa), !ID_Faixa)
                                   LiFaixaID.SubItems(1) = Format(IIf(IsNull(!Faixa), 0, !Faixa), cMaskCurrency)
                                   LiFaixaID.SubItems(2) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewFaixas.Close
        Set rstListViewFaixas = Nothing
        S_ListViewColor Me, ListViewFaixas, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstFaixa, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstFaixa, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstFaixa, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstFaixa, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_CadastroProdutosFaixas|ID_Faixa/Faixa/Valor|ID_Faixa/Faixa/Valor|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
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

        If Trim(vrtIDFaixa.Text) = vbNullString Then
           S_ErroBox "Sem Faixa de Equipamento ativo...", "Para poder excluir é necessário que o Equipamento esteja ativo em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir este Equipamento ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_CadastroProdutosFaixas", vrtIDFaixa.Text, "Faixa") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewFaixas

GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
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
                    If Not FFaixa("Produto") Then Exit Sub
                    If Not FFaixa("Faixa") Then Exit Sub
                    If Not FFaixa("Valor") Then Exit Sub

        S_Message "Gravando..."
                    With rstFaixa
                           If Trim(vrtIDFaixa.Text) = vbNullString Then
                               .AddNew
                           Else
                              .Find "ID_Faixa=" & vrtIDFaixa.Text, , adSearchBackward
                              If Not rstFaixa.EOF Then
                                  If MsgBox("Faixa de Equipamento já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Else
                                  .AddNew
                               End If
                            End If

                            !ID_Empresa = EmpresaID
                            !ID_Produto = comboProduto.ID
                            !Faixa = CDbl(IIf(Trim(txtFaixa.Text) = vbNullString, "0", txtFaixa.Text))
                            !Valor = CDbl(IIf(Trim(txtValor.Text) = vbNullString, "0", txtValor.Text))
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewFaixas

        S_LockButton Me, False

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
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
                  Next
                  txtFaixa.SetFocus

        S_LockButton Me, False
        Let pRecordCountActual = rstFaixa.RecordCount
        S_ShotCutKeyBaseboard rstFaixa.AbsolutePosition, rstFaixa.RecordCount, Me

        S_EndOFMessage
        Exit Sub

errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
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

        With rstFaixa
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          vrtIDFaixa.Text = !ID_Faixa
                          comboProduto.ID = IIf(IsNull(!ID_Produto), 0, !ID_Produto)
                          txtFaixa.Text = IIf(IsNull(!Faixa), vbNullString, !Faixa)
                          txtValor.Text = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                          
                          SListViewFaixas
                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With

GoSToLoad:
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

Private Function FFaixa(argFields As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case argFields
               Case "Faixa"
                    If Trim(txtFaixa.Text) = vbNullString Then
                       S_ErroBox "A Faixa não foi informada.", _
                                 "Informe a faixa que deseja trabalhar.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Valor"
                    If Trim(txtValor.Text) = vbNullString Then
                       S_ErroBox "O Valor da Faixa não foi informado.", _
                                 "Informe o valor do Equipamento que deseja.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Produto"
                    If comboProduto.ID = 0 Then
                       S_ErroBox "O Equipamento não foi informado.", _
                                 "Informe o produto que deseja.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case argFields
                  Case "Faixa": txtFaixa.SetFocus
                  Case "Valor": txtValor.SetFocus
                  Case "Produto": comboProduto.SetFocus
           End Select
        End If

        FFaixa = Flag
        S_EndOFMessage
End Function

Private Sub comboProduto_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comboProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFaixa("Produto") Then txtFaixa.SetFocus
        End If
End Sub

Private Sub comboProduto_LostFocus()
        If comboProduto.ID > 0 Then
           SToNew
           SListViewFaixas
        End If
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                    With VendasProdutos
                         .PassVarWhoTable = "Produtos"
                         If comboProduto.ID > 0 Then
                            .txtAutomatico.Text = comboProduto.ID
                         Else
                            .Show
                         End If
                    End With
        End Select
End Sub

Private Sub CommandButtonRodape_Click(Index As Integer)
        Select Case Index
               Case 0: S_Help Me
               Case 1
        End Select
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
            Select Case Index
                   Case 0
                        .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Codigo/DescricaoResumida|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboProduto"
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF1: S_Help Me
               Case vbKeyF4: SToReport
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                    Let CountControl = CountControl + 1
                    Select Case CountControl
                           Case 0: comboProduto.SetFocus
                           Case 1: ListViewFaixas.SetFocus
                           Case Else
                                Let CountControl = 0
                                comboProduto.SetFocus
                    End Select
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           '''on error GoTo 0
        Else
           '''on error GoTo errGoForm_Load
        End If

        S_Message "Janela da Tabela de Faixa de Produtos..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Faixa de Equipamento", "Faixa", True, True
                  Show
                   
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroProdutosFaixas") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewFaixa = "Select * " & _
                                     "From Vendas_CadastroProdutosFaixas " & _
                                     "Where (((Vendas_CadastroProdutosFaixas.FlagExclusao)=False) and ((Vendas_CadastroProdutosFaixas.ID_Empresa)=" & EmpresaID & ")) " & _
                                     "Order By Vendas_CadastroProdutosFaixas.Faixa"

        S_Message "Abrindo banco de dados..."
                  Set rstFaixa = CreateObject("ADODB.RecordSet")
                  Set rstFaixa.ActiveConnection = CnnConexao
                  rstFaixa.Open SqlViewFaixa, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  Me.KeyPreview = IniRegisterSuportShortcutKey
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstFaixa.AbsolutePosition, rstFaixa.RecordCount, Me
                  Let pRecordCountActual = rstFaixa.RecordCount
                  SCombo
                  SListViewFaixas

        S_Message "Posicionamento de registro..."
                  SPosicionamento

        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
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
        ''on error Resume Next

        rstFaixa.Close
        Set rstFaixa = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewFaixas_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewFaixas, ColumnHeader.Index - 1
End Sub

Private Sub ListViewFaixas_DblClick()
        SViewFaixa
End Sub

Private Sub ListViewFaixas_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewFaixa
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6: SToExclude
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Faixa..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstFaixa
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Faixa=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtFaixa_Change()
        S_LockButton Me, True
End Sub

Private Sub txtFaixa_GotFocus()
        With txtFaixa
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtFaixa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFaixa("Faixa") Then
              With rstFaixa
                   If .RecordCount > 0 Then
                      .MoveLast: .MoveFirst
                      .Find "Faixa=" & txtFaixa.Text
                      If Not .EOF Then SListViewFaixas ' SToLoad
                   End If
              End With
              txtValor.SetFocus
           End If
        End If
End Sub

Private Sub txtFaixa_LostFocus()
        txtFaixa.BackColor = IniColorLostFocus
        SListViewFaixas
End Sub

Private Sub txtValor_Change()
        S_LockButton Me, True
End Sub

Private Sub txtValor_GotFocus()
        With txtValor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub txtValor_LostFocus()
        txtValor.BackColor = IniColorLostFocus
End Sub
