VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasTabelasGenericas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Linha do Produto"
   ClientHeight    =   6870
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9960
   Icon            =   "Vendas_TabelaGenericas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6870
   ScaleWidth      =   9960
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Vendas_TabelaGenericas.frx":030A
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   20
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   8880
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   9
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   10
         ToolTipText     =   "Ir para o próximo cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":20B54
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   11
         ToolTipText     =   "Ir para a último cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":217A6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   12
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
         Picture         =   "Vendas_TabelaGenericas.frx":223F8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   13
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
         Picture         =   "Vendas_TabelaGenericas.frx":2801A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Exclusão do cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":28E6C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   15
         ToolTipText     =   "Gravar ou Alterar um Cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":2AFA6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Incluir uma novo Cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":2B3F8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Ir para a primeiro cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":3169E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Voltar para o cliente anterior."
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
         Picture         =   "Vendas_TabelaGenericas.frx":322F0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Sair do cadastro de Cliente."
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
         Picture         =   "Vendas_TabelaGenericas.frx":32F42
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameBloqueio 
      Height          =   5415
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   960
      Width           =   8775
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1440
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   600
         Width           =   7215
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   7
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
         TabIndex        =   6
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   1440
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   2
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtIDGenerica 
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
      Begin MSComctlLib.ListView ListViewGenerica 
         Height          =   4335
         Left            =   1440
         TabIndex        =   1
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   7215
         _ExtentX        =   12726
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
         Index           =   2
         Left            =   105
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   630
         Width           =   1140
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8160
         Picture         =   "Vendas_TabelaGenericas.frx":33394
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
         Left            =   540
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da Bloqueio..."
         Top             =   270
         Width           =   705
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   2064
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
      Picture         =   "Vendas_TabelaGenericas.frx":3369E
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   9960
      X2              =   -480
      Y1              =   6480
      Y2              =   6480
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   23
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Vendas_TabelaGenericas.frx":3BC60
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   7800
      TabIndex        =   22
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6480
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Vendas_TabelaGenericas.frx":3D96A
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "VendasTabelasGenericas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstGenerica As New ADODB.Recordset
Dim SqlViewGenerica As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiGenericaID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Dim Tabela As String
Dim NomeCaption As String
Dim CampoID As String
Dim TabelaListView As String

Private myWhoTable As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstGenerica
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
        Select Case myWhoTable
               Case "Bloqueios"
                    S_Reports "rptVendasTabelaGenerica.rpt", "Vendas_TabelaGenerica", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Regime Tributario"
                    S_Reports "rptVendasTabelaRegimeTributario.rpt", "Vendas_TabelaRegimeTributario", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Situacao Cliente"
                    S_Reports "rptVendasTabelaSituacaoCliente.rpt", "Vendas_TabelaSituacaoCliente", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Situacao Orcamento"
                    S_Reports "rptVendasTabelaSituacaoOrcamento.rpt", "Vendas_TabelaSituacaoOrcamento", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de Frete"
                    S_Reports "rptVendasTabelaTipoDeFrete.rpt", "Vendas_TabelaTipoDeFrete", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de ICMS"
                    S_Reports "rptVendasTabelaTipoDeICMS.rpt", "Vendas_TabelaTipoDeICMS", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de IPI"
                    S_Reports "rptVendasTabelaTipoDeIPI.rpt", "Vendas_TabelaTipoDeIPI", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
               Case "Tipo de Transporte"
                    S_Reports "rptVendasTabelaTipoDeTransporte.rpt", "Vendas_TabelaTipoDeTransporte", cOpcaoDireta, IIf(Trim(txtIDGenerica.Text) = vbNullString, 0, txtIDGenerica.Text)
        End Select

        S_EndOFMessage
End Sub

Private Sub SViewGenerica()
        Dim Criterio As String
        
        Let Criterio = CampoID & "=" & Trim(Mid((ListViewGenerica.SelectedItem.Key), 4, Len(ListViewGenerica.SelectedItem.Key) - 3))
        
        With rstGenerica
             If .RecordCount > 0 Then .MoveFirst
             .Find Criterio
             If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SListViewGenerica()
        S_Message "Carregando Consulta..."
                  Dim rstListViewGenerica As New ADODB.Recordset
                  Dim SqlViewListViewGenerica As String
                  
                  Let SqlViewListViewGenerica = "SPVendas_ListViewTabelaBloqueio"
                  Set rstListViewGenerica = CreateObject("ADODB.RecordSet")
                  Set rstListViewGenerica.ActiveConnection = CnnConexao
                  rstListViewGenerica.Open SqlViewGenerica, CnnConexao, adOpenKeyset, adCmdTable
                  
        S_Message "Cria o cabecalho..."
                    With ListViewGenerica
                         .ColumnHeaders.Clear
                         .ListItems.Clear
                         .ColumnHeaders.Add , , "ID", 0
                         .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
                         .ColumnHeaders.Add , , "Descrição", 5600, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewGenerica
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiGenericaID = ListViewGenerica.ListItems.Add(, "ID" & Str(.Fields(0)), .Fields(0))
                                   LiGenericaID.SubItems(1) = F_Zero(CStr(IIf(IsNull(.Fields(0)), 0, .Fields(0))), 4)
                                   LiGenericaID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewGenerica.Close
        Set rstListViewGenerica = Nothing
        S_ListViewColor Me, ListViewGenerica, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstGenerica, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstGenerica, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstGenerica, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstGenerica, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_TabelaBloqueio|ID_Bloqueio/Descricao|ID_Bloqueio/Descrição|1|2"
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

        If Trim(txtIDGenerica.Text) = vbNullString Then
           S_ErroBox "Sem Generica ativo...", "Para poder excluir é necessário que o Generica esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir este Generica?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister(Tabela, txtIDGenerica.Text, "Bloqueio") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewGenerica
                    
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

        S_Message "Consistindo dados para gravação..."
                    If Not FGenerica("Descricao") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstGenerica
                           If Trim(txtIDGenerica.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Generica=" & txtIDGenerica.Text, , adSearchBackward
                                If Not rstGenerica.EOF Then
                                   If MsgBox("Generica já existe, Deseja altero-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !ID_Empresa = EmpresaID
                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewGenerica
        
        Let lSave = False: S_Buttom "IO", lSave, Me
        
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
                txtDescricao.SetFocus
        
        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstGenerica.RecordCount
        S_ShotCutKeyBaseboard rstGenerica.AbsolutePosition, rstGenerica.RecordCount, Me
        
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
              ''on error GoTo 0
           Else
               ''on error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstGenerica
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDGenerica.Text = .Fields(0)
                          txtCodigo.Text = F_Zero(CStr(.Fields(0)), 4)
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                               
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

Private Function FGenerica(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "A Linha de Produto não foi preenchida...", _
                                 "Informe o código da Linha de Produto que deseja.", _
                                 "Validação de Campo - Descrição."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Descricao": txtDescricao.SetFocus
           End Select
        End If
        
        FGenerica = Flag
        S_EndOFMessage
End Function

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniToShowShortcutKeyboardKeys Then
           Select Case KeyCode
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
                                    Case 0: txtDescricao.SetFocus
                                    Case 1: ListViewGenerica.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtDescricao.SetFocus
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
        
        S_Message "Definindo Tabela a trabalhar..."
                  Select Case myWhoTable
                         Case "Bloqueios"
                              Let Tabela = "Vendas_TabelaBloqueio"
                              Let NomeCaption = "Tabela de Bloqueios"
                              Let CampoID = "ID_Bloqueio"
                              Let TabelaListView = "SPVendas_ListViewTabelaBloqueio"
                         Case "Regime Tributario"
                              Let Tabela = "Vendas_TabelaRegimeTributario"
                              Let NomeCaption = "Tabela de Regime Tributário"
                              Let CampoID = "ID_RegimeTributario"
                              Let TabelaListView = "SPVendas_ListViewTabelaRegimeTributario"
                         Case "Situacao Cliente"
                              Let Tabela = "Vendas_TabelaSituacaoCliente"
                              Let NomeCaption = "Tabela de Situacao do Cliente"
                              Let CampoID = "ID_SituacaoCliente"
                              Let TabelaListView = "SPVendas_ListViewTabelaSituacaoCliente"
                         Case "Situacao Orcamento"
                              Let Tabela = "Vendas_TabelaSituacaoOrcamento"
                              Let NomeCaption = "Tabela de Situação do Orçamento"
                              Let CampoID = "ID_SituacaoOrcamento"
                              Let TabelaListView = "SPVendas_ListViewTabelaSituacaoOrcamento"
                         Case "Tipo de Frete"
                              Let Tabela = "Vendas_TabelaTipoDeFrete"
                              Let NomeCaption = "Tabela de Tipo de Frete"
                              Let CampoID = "ID_TipoDeFrete"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeFrete"
                         Case "Tipo de ICMS"
                              Let Tabela = "Vendas_TabelaTipoDeICMS"
                              Let NomeCaption = "Tabela de Tipo de ICMS"
                              Let CampoID = "ID_TipoDeICMS"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeICMS"
                         Case "Tipo de IPI"
                              Let Tabela = "Vendas_TabelaTipoDeIPI"
                              Let NomeCaption = "Tabela de Tipo de IPI"
                              Let CampoID = "ID_TipoDeIPI"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeIPI"
                         Case "Tipo de Transporte"
                              Let Tabela = "Vendas_TabelaTipoDeTransporte"
                              Let NomeCaption = "Tabela de Tipo de Transporte"
                              Let CampoID = "ID_TipoDeTransporte"
                              Let TabelaListView = "SPVendas_ListViewTabelaTipoDeTransporte"
                         Case "Condicoes de Pagamento"
                              Let Tabela = "Faturamento_TabelaCondicoesDePagamento"
                              Let NomeCaption = "Tabela de Condições de Pagamento"
                              Let CampoID = "ID_CondicaoDePagamento"
                              Let TabelaListView = "SPFaturamento_ListViewTabelaCondicaoDePagamento"
                  End Select
                  
        S_Message "Janela da Tabela de Tipo de Embalagem..."
                  Let VersaoWin = "V1.0.0.1 - " & NomeCaption
                  S_CenterFormsSon GestaoEmpresarial, Me, 800
                  Me.Caption = VersaoWin
                  
                  With mctopbannerTela
                       '.Picture = EmpresaLogotipo
                       .BannerCaption = NomeCaption
                       .BannerDescription = "Tabela."
                  End With
                  Set mctopbannerTela.PictureBackground = piclogo.Picture
                  
         S_Message "Setar cores da janela"
                   Me.BackColor = RGB(192, 223, 239)
                  
                   Dim Controles As Control
                   For Each Controles In Me.Controls
                       If TypeOf Controles Is Frame Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is Label Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is ListView Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(192, 223, 239)
                   Next
                   
                   'Botôes
                   Dim CountButton As Integer
                   For CountButton = 0 To mcroundbuttonMenu.Count - 1
                       mcroundbuttonMenu(CountButton).BackColor = RGB(192, 223, 239) ' RGB(218, 218, 186)
                   Next
                   txtCodigo.BackColor = RGB(192, 223, 239)
        Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables(Tabela) Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewGenerica = "Select * " & _
                                        "From " & Tabela & " Where ((" & Tabela & ".FlagExclusao)=False)"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstGenerica = CreateObject("ADODB.RecordSet")
                  Set rstGenerica.ActiveConnection = CnnConexao
                  rstGenerica.Open SqlViewGenerica, CnnConexao, adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstGenerica.AbsolutePosition, rstGenerica.RecordCount, Me
                  Let pRecordCountActual = rstGenerica.RecordCount
                  SListViewGenerica
        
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
        On Error Resume Next
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        rstGenerica.Close
        Set rstGenerica = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\GestaoEmpresarial.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewGenerica_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewGenerica, ColumnHeader.Index - 1
End Sub

Private Sub ListViewGenerica_DblClick()
        SViewGenerica
End Sub

Private Sub ListViewGenerica_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewGenerica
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
        S_Message "Ativando auto busca pelo ID do Generica..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstGenerica
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Generica=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & txtDescricao.Text
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With rstGenerica
                .Find "Descricao='" & txtDescricao.Text & "'"
                If Not .EOF Then
                   SToLoad
                Else
                   If IniRegisterFieldLast Then SToSave
                End If
           End With
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub
