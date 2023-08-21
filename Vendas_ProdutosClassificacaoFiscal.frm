VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasProdutosClassificacaoFiscal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Classificação Fiscal"
   ClientHeight    =   7875
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10530
   Icon            =   "Vendas_ProdutosClassificacaoFiscal.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7875
   ScaleWidth      =   10530
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6135
      Left            =   8880
      ScaleHeight     =   6135
      ScaleWidth      =   1815
      TabIndex        =   18
      Top             =   1080
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Relatórios"
         Top             =   1320
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Relatório"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":2014
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Exclusão de cliente."
         Top             =   2880
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Excluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":2E66
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Gravar ou Alterar um cliente."
         Top             =   3720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Gravar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":3180
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   23
         ToolTipText     =   "Incluir um novo cliente"
         Top             =   4560
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Novo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":35D2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   24
         ToolTipText     =   "Sair do cadastro de cliente."
         Top             =   5400
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":3EB4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   25
         ToolTipText     =   "Ir para o próximo registro."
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
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":4013
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   26
         ToolTipText     =   "Ir para o último registro."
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
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":4C65
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   27
         ToolTipText     =   "Ir para o primeiro registro."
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
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":58B7
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   28
         ToolTipText     =   "Voltar para o registro anterior."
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
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":6509
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameClassificacaoFiscal 
      Height          =   6135
      Index           =   0
      Left            =   60
      TabIndex        =   6
      Top             =   960
      Width           =   8775
      Begin SimpleCombo.Combo ComboTipoDeIPI 
         Height          =   315
         Left            =   5040
         TabIndex        =   3
         ToolTipText     =   "Informe o tipo de IPI."
         Top             =   960
         Width           =   3615
         _ExtentX        =   6376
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
      Begin VB.TextBox txtPorcentagemIPI 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1080
         MaxLength       =   12
         TabIndex        =   2
         ToolTipText     =   "Informe a porcentagem da Classificação fiscal. Apenas o valor."
         Top             =   960
         Width           =   1815
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1080
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   600
         Width           =   7575
      End
      Begin VB.TextBox txtClassificacaoFiscal 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   5040
         MaxLength       =   10
         TabIndex        =   0
         ToolTipText     =   "Informe a Classificação Fiscal."
         Top             =   240
         Width           =   3015
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   10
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
         TabIndex        =   9
         Top             =   1320
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   1080
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   5
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtIDClassificacaoFiscal 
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
      Begin MSComctlLib.ListView ListViewClassificacaoFiscal 
         Height          =   4695
         Left            =   1080
         TabIndex        =   4
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1320
         Width           =   7575
         _ExtentX        =   13361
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Classificação:"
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
         Left            =   3480
         TabIndex        =   14
         ToolTipText     =   "Descrição por extenso da ClassificacaoFiscal..."
         Top             =   270
         Width           =   1485
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de IPI:"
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
         Left            =   3960
         TabIndex        =   13
         ToolTipText     =   "Descrição por extenso da ClassificacaoFiscal..."
         Top             =   990
         Width           =   1020
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "% IPI:"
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
         Index           =   3
         Left            =   510
         TabIndex        =   12
         ToolTipText     =   "Descrição por extenso da ClassificacaoFiscal..."
         Top             =   990
         Width           =   495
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   2
         Left            =   30
         TabIndex        =   11
         ToolTipText     =   "Descrição por extenso da ClassificacaoFiscal..."
         Top             =   630
         Width           =   975
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8160
         Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":715B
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
         Left            =   180
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da ClassificacaoFiscal..."
         Top             =   270
         Width           =   705
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   10530
      _ExtentX        =   18574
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
      Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":7465
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   10560
      X2              =   0
      Y1              =   7320
      Y2              =   7320
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   17
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Vendas_ProdutosClassificacaoFiscal.frx":7481
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   495
      Index           =   1
      Left            =   8880
      TabIndex        =   16
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7320
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;873"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "VendasProdutosClassificacaoFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstClassificacaoFiscal As New ADODB.Recordset
Dim SqlViewClassificacaoFiscal As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiClassificacaoFiscalID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstClassificacaoFiscal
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
          S_Reports "rptVendasTabelaClassificacaoFiscal.rpt", "Vendas_TabelaClassificacaoFiscal", cOpcaoDireta, IIf(Trim(txtIDClassificacaoFiscal.Text) = vbNullString, 0, txtIDClassificacaoFiscal.Text)
          S_EndOFMessage
End Sub

Private Sub SViewClassificacaoFiscal()
        Dim Criterio As String

        Let Criterio = "ID_ClassificacaoFiscal=" & Trim(Mid((ListViewClassificacaoFiscal.SelectedItem.Key), 4, Len(ListViewClassificacaoFiscal.SelectedItem.Key) - 3))

        With rstClassificacaoFiscal
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewClassificacaoFiscal()
        S_Message "Carregando Consulta..."
                  Dim rstListViewClassificacaoFiscal As New ADODB.Recordset
                  Dim cmdListViewClassificacaoFiscal As New ADODB.Command

                  Set cmdListViewClassificacaoFiscal.ActiveConnection = CnnConexao
                      cmdListViewClassificacaoFiscal.CommandText = "SPVendas_ListViewClassificacaoFiscal"
                  Set rstListViewClassificacaoFiscal = cmdListViewClassificacaoFiscal.Execute(, Array(EmpresaID), adCmdStoredProc)

        S_Message "Cria o cabecalho..."
                    With ListViewClassificacaoFiscal
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
                           .ColumnHeaders.Add , , "Classificação Fiscal", 1700, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 3000, lvwColumnLeft
                           .ColumnHeaders.Add , , "IPI %", 600, lvwColumnRight
                           .ColumnHeaders.Add , , "Tipo de IPI", 1200, lvwColumnLeft
                     End With

        S_Message "Carga de registro..."
                  With rstListViewClassificacaoFiscal
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiClassificacaoFiscalID = ListViewClassificacaoFiscal.ListItems.Add(, "ID" & Str(!ID_ClassificacaoFiscal), !ID_ClassificacaoFiscal)
                                   LiClassificacaoFiscalID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiClassificacaoFiscalID.SubItems(2) = IIf(IsNull(!ClassificacaoFiscal), vbNullString, !ClassificacaoFiscal)
                                   LiClassificacaoFiscalID.SubItems(3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiClassificacaoFiscalID.SubItems(4) = IIf(IsNull(!PorcentagemIPI), vbNullString, !PorcentagemIPI)
                                   LiClassificacaoFiscalID.SubItems(5) = IIf(IsNull(!IPI), vbNullString, !IPI)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewClassificacaoFiscal.Close
        Set rstListViewClassificacaoFiscal = Nothing
        S_ListViewColor Me, ListViewClassificacaoFiscal, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_NavigateRegister(rstClassificacaoFiscal, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstClassificacaoFiscal, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstClassificacaoFiscal, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_NavigateRegister(rstClassificacaoFiscal, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_TabelaClassificacaoFiscal|ID_ClassificacaoFiscal/Codigo/ClassificacaoFiscal|ID_ClassificacaoFiscal/Codigo/ClassificacaoFiscal|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDClassificacaoFiscal.Text) = vbNullString Then
           S_ErroBox "Sem Classificação Fiscal ativa...", "Para poder excluir é necessário que a Classificação Fiscal esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir esta Classificação Fiscal ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_TabelaClassificacaoFiscal", txtIDClassificacaoFiscal.Text, "ClassificacaoFiscal") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewClassificacaoFiscal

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
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FClassificacaoFiscal("ClassificacaoFiscal") Then Exit Sub

        S_Message "Gravando..."
                    With rstClassificacaoFiscal
                           If Trim(txtIDClassificacaoFiscal.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_ClassificacaoFiscal=" & txtIDClassificacaoFiscal.Text, , adSearchBackward
                                If Not rstClassificacaoFiscal.EOF Then
                                   If MsgBox("Classificação Fiscal já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If

                            !ID_Empresa = EmpresaID
                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, !ID_ClassificacaoFiscal, txtCodigo.Text)
                            !ClassificacaoFiscal = IIf(Trim(txtClassificacaoFiscal.Text) = vbNullString, Null, txtClassificacaoFiscal.Text)
                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                            !PorcentagemIPI = CDbl(IIf(Trim(txtPorcentagemIPI.Text) = vbNullString, "0", txtPorcentagemIPI.Text))
                            !ID_TipoDeIPI = ComboTipoDeIPI.ID
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewClassificacaoFiscal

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
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                For Each Controles In Me.Controls
                     If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                     If TypeOf Controles Is Combo Then Controles.ID = 0
                Next
                Me.Caption = VersaoWin
                txtClassificacaoFiscal.SetFocus

        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstClassificacaoFiscal.RecordCount
        S_ShotCutKeyBaseboard rstClassificacaoFiscal.AbsolutePosition, rstClassificacaoFiscal.RecordCount, Me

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
              'On Error GoTo 0
           Else
               'On Error GoTo errGoSToLoad
           End If

        SToNew

        With rstClassificacaoFiscal
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtIDClassificacaoFiscal.Text = !ID_ClassificacaoFiscal
                          txtCodigo.Text = F_Zero(CStr(!ID_ClassificacaoFiscal), 4)
                          txtClassificacaoFiscal.Text = IIf(IsNull(!ClassificacaoFiscal), vbNullString, !ClassificacaoFiscal)
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                          txtPorcentagemIPI.Text = Format(IIf(IsNull(!PorcentagemIPI), 0, !PorcentagemIPI), cMaskCurrency)
                          ComboTipoDeIPI.ID = IIf(IsNull(!ID_TipoDeIPI), 0, !ID_TipoDeIPI)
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

Private Function FClassificacaoFiscal(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "ClassificacaoFiscal"
                    If Trim(txtClassificacaoFiscal.Text) = vbNullString Then
                       S_ErroBox "A Classificação Fiscal não foi preenchida...", _
                                 "Informe o código da Classificação Fiscal que deseja.", _
                                 "Validação de Campo - Classificação Fiscal."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "ClassificacaoFiscal": txtClassificacaoFiscal.SetFocus
           End Select
        End If

        FClassificacaoFiscal = Flag
        S_EndOFMessage
End Function

Private Sub ComboTipoDeIPI_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboTipoDeIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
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
                  Case vbKeyF5:  SToSearch
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8:  SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtClassificacaoFiscal.SetFocus
                                    Case 1: ListViewClassificacaoFiscal.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtClassificacaoFiscal.SetFocus
                          End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           ''On Error GoTo 0
        Else
           ''On Error GoTo errGoForm_Load
        End If

        S_Message "Janela da Tabela de Classificação Fiscal..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela de Classificação Fiscal", "Classificação Fiscal.", True, True
                  txtCodigo.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_TabelaClassificacaoFiscal") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabelaCbo_TipoDeIPI") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewClassificacaoFiscal = "Select * " & _
                                                   "From Vendas_TabelaClassificacaoFiscal " & _
                                                         "Where (((Vendas_TabelaClassificacaoFiscal.FlagExclusao)=False) and ((Vendas_TabelaClassificacaoFiscal.ID_Empresa)=" & EmpresaID & ")) " & _
                                                         "Order By Vendas_TabelaClassificacaoFiscal.ClassificacaoFiscal"

        S_Message "Carregando combo..."
                  Dim rstComboTipoDeIPI As New ADODB.Recordset
                  Dim SqlViewTipoDeIPI As String

                  Let SqlViewTipoDeIPI = "SystemTabelaCbo_TipoDeIPI"
                  Set rstComboTipoDeIPI = CreateObject("ADODB.RecordSet")
                  Set rstComboTipoDeIPI.ActiveConnection = CnnConexao
                  rstComboTipoDeIPI.Open SqlViewTipoDeIPI, , adOpenForwardOnly, adLockReadOnly
                  With rstComboTipoDeIPI
                       If .RecordCount > 0 Then .MoveFirst
                       ComboTipoDeIPI.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboTipoDeIPI = Nothing
                  End With

        S_Message "Abrindo banco de dados..."
                  Set rstClassificacaoFiscal = CreateObject("ADODB.RecordSet")
                  Set rstClassificacaoFiscal.ActiveConnection = CnnConexao
                  rstClassificacaoFiscal.Open SqlViewClassificacaoFiscal, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstClassificacaoFiscal.AbsolutePosition, rstClassificacaoFiscal.RecordCount, Me
                  Let pRecordCountActual = rstClassificacaoFiscal.RecordCount
                  SListViewClassificacaoFiscal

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
        'On Error Resume Next

        rstClassificacaoFiscal.Close
        Set rstClassificacaoFiscal = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewClassificacaoFiscal_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewClassificacaoFiscal, ColumnHeader.Index - 1
End Sub

Private Sub ListViewClassificacaoFiscal_DblClick()
        SViewClassificacaoFiscal
End Sub

Private Sub ListViewClassificacaoFiscal_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewClassificacaoFiscal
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
        S_Message "Ativando auto busca pelo ID do ClassificacaoFiscal..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstClassificacaoFiscal
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_ClassificacaoFiscal=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtClassificacaoFiscal_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtClassificacaoFiscal_GotFocus()
        With txtClassificacaoFiscal
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtClassificacaoFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FClassificacaoFiscal("ClassificacaoFiscal") Then
               With rstClassificacaoFiscal
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "ClassificacaoFiscal='" & txtClassificacaoFiscal.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            txtDescricao.SetFocus
        End If
End Sub

Private Sub txtClassificacaoFiscal_LostFocus()
        txtClassificacaoFiscal.BackColor = IniColorLostFocus
End Sub

Private Sub TxtCodigo_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtClassificacaoFiscal.SetFocus
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & txtClassificacaoFiscal.Text & "-" & txtDescricao.Text
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPorcentagemIPI.SetFocus
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtPorcentagemIPI_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtPorcentagemIPI_GotFocus()
        With txtPorcentagemIPI
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPorcentagemIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           ComboTipoDeIPI.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPorcentagemIPI_LostFocus()
        txtPorcentagemIPI.BackColor = IniColorLostFocus
End Sub
