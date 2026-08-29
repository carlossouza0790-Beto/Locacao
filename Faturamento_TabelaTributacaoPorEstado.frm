VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoTabelaTributacaoPorEstado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Tributação por Estado"
   ClientHeight    =   7095
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11565
   Icon            =   "Faturamento_TabelaTributacaoPorEstado.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   11565
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   975
      TabIndex        =   14
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   15
         ToolTipText     =   "Ir para o Próximo Produtos."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   16
         ToolTipText     =   "Ir para a último Produtos."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":0F5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   17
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":1BAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   18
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":77D0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Exclusão do Produtos."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":8622
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Gravar ou Alterar um Produtos."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":A75C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Incluir uma novo Produtos."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":ABAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Ir para a Primeiro Produto."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":10E54
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   23
         ToolTipText     =   "Voltar para o Produto anterior."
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":11AA6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   24
         ToolTipText     =   "Sair do cadastro de Produtos."
         Top             =   5040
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
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":126F8
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameTributacaoPorEstado 
      Height          =   5655
      Index           =   0
      Left            =   60
      TabIndex        =   4
      Top             =   960
      Width           =   10455
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   3480
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":12B4A
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   3480
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":14844
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   240
         Width           =   375
      End
      Begin SimpleCombo.Combo comboUFDestino 
         Height          =   315
         Left            =   2040
         TabIndex        =   0
         ToolTipText     =   "Informe o tipo de IPI."
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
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
      Begin VB.TextBox txtPorcentagemICMS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   2
         ToolTipText     =   "Informe a porcentagem da Classificação fiscal. Apenas o valor."
         Top             =   960
         Width           =   1815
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
      Begin VB.TextBox txtIDTributacaoPorEstado 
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
         TabIndex        =   5
         Top             =   960
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewTributacaoPorEstado 
         Height          =   5295
         Left            =   3960
         TabIndex        =   3
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   240
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   9340
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin SimpleCombo.Combo comboUFOrigem 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         ToolTipText     =   "Informe o tipo de IPI."
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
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
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado Origem:"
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
         Left            =   630
         TabIndex        =   10
         ToolTipText     =   "Descrição por extenso da TributacaoPorEstado..."
         Top             =   630
         Width           =   1395
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado Destino:"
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
         Left            =   600
         TabIndex        =   9
         ToolTipText     =   "Descrição por extenso da TributacaoPorEstado..."
         Top             =   270
         Width           =   1425
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "% ICMS:"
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
         Left            =   1275
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da TributacaoPorEstado..."
         Top             =   990
         Width           =   750
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   9840
         Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":1653E
         Top             =   120
         Width           =   480
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1170
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   11565
      _ExtentX        =   20399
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
      Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":16848
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   11520
      Y1              =   6720
      Y2              =   6720
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   9360
      TabIndex        =   26
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6720
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":16864
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10920
      TabIndex        =   25
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6720
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Faturamento_TabelaTributacaoPorEstado.frx":16B7E
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "FaturamentoTabelaTributacaoPorEstado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTributacaoPorEstado As New ADODB.Recordset
Dim SqlViewTributacaoPorEstado As String

Dim pRecordCountActual
Dim LiTributacaoPorEstadoID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SToKeyPress()
          Select Case Screen.ActiveControl.Name
                 Case "comboUFOrigem": CommandButtonTable(0).Value = True
                 Case "comboUFDestino": CommandButtonTable(1).Value = True
          End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next

          With rstTributacaoPorEstado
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
          S_Reports "rptFaturamentoTabelaTributacaoPorEstado.rpt", "Faturamento_TabelaTributacaoPorEstado", cOpcaoDireta, IIf(Trim(txtIDTributacaoPorEstado.Text) = vbNullString, 0, txtIDTributacaoPorEstado.Text)
          S_EndOFMessage
End Sub

Private Sub SViewTributacaoPorEstado()
        Dim Criterio As String
        
        Let Criterio = "ID_Tributacao=" & Trim(Mid((ListViewTributacaoPorEstado.SelectedItem.Key), 4, Len(ListViewTributacaoPorEstado.SelectedItem.Key) - 3))
        
        With rstTributacaoPorEstado
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SListViewTributacaoPorEstado()
        S_Message "Carregando Consulta..."
                  Dim rstListViewTributacaoPorEstado As New ADODB.Recordset
                  Dim SqlViewListViewTributacaoPorEstado As String
                  
                  Let SqlViewListViewTributacaoPorEstado = "SPFaturamento_ListViewTributacaoPorEstado"
                  Set rstListViewTributacaoPorEstado = CreateObject("ADODB.RecordSet")
                  Set rstListViewTributacaoPorEstado.ActiveConnection = CnnConexao
                  rstListViewTributacaoPorEstado.Open SqlViewListViewTributacaoPorEstado, , adOpenForwardOnly, adLockReadOnly
                  
        S_Message "Cria o cabecalho..."
                    With ListViewTributacaoPorEstado
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "UF Destino", 1700, lvwColumnCenter
                           .ColumnHeaders.Add , , "UF Origem", 1700, lvwColumnCenter
                           .ColumnHeaders.Add , , "% ICMS", 2100, lvwColumnRight
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewTributacaoPorEstado
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiTributacaoPorEstadoID = ListViewTributacaoPorEstado.ListItems.Add(, "ID" & Str(!ID_Tributacao), !ID_Tributacao)
                                   LiTributacaoPorEstadoID.SubItems(1) = IIf(IsNull(!UFDestino), vbNullString, !UFDestino)
                                   LiTributacaoPorEstadoID.SubItems(2) = IIf(IsNull(!UFOrigem), vbNullString, !UFOrigem)
                                   LiTributacaoPorEstadoID.SubItems(3) = IIf(IsNull(!Icms), vbNullString, !Icms)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewTributacaoPorEstado.Close
        Set rstListViewTributacaoPorEstado = Nothing
        S_ListViewColor Me, ListViewTributacaoPorEstado, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstTributacaoPorEstado, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstTributacaoPorEstado, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstTributacaoPorEstado, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstTributacaoPorEstado, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Faturamento_TabelaTributacaoPorEstado|ID_Tributacao/UFDestino/UFOrigem|ID_Tributacao/UFDestino/UFOrigem|1|2"
             .PassVarWhoSql = "SELECT Faturamento_TabelaTributacaoPorEstado.ID_Tributacao, SystemTabela_Estado.Sigla AS UFDestino, SystemTabela_Estado_1.Sigla AS UFOrigem " & _
                              "FROM (Faturamento_TabelaTributacaoPorEstado LEFT JOIN SystemTabela_Estado ON Faturamento_TabelaTributacaoPorEstado.ID_UFDestino = SystemTabela_Estado.ID_Estado) LEFT JOIN SystemTabela_Estado AS SystemTabela_Estado_1 ON Faturamento_TabelaTributacaoPorEstado.ID_UFOrigem = SystemTabela_Estado_1.ID_Estado " & _
                              "WHERE (((Faturamento_TabelaTributacaoPorEstado.FlagExclusao)=False) AND ((Faturamento_TabelaTributacaoPorEstado.ID_Empresa)=" & EmpresaID & "))"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToExclude
        End If

        If Trim(txtIDTributacaoPorEstado.Text) = vbNullString Then
           S_ErroBox "Sem Tributação por Estado ativa...", "Para poder excluir é necessário que a Tributação por Estado esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir esta Tributação por Estado ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Faturamento_TabelaTributacaoPorEstado", txtIDTributacaoPorEstado.Text, "Tributacao") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     rstTributacaoPorEstado.Requery
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewTributacaoPorEstado
                    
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                  If Not FTributacaoPorEstado("TributacaoPorEstado") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstTributacaoPorEstado
                           If Trim(txtIDTributacaoPorEstado.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_TributacaoPorEstado=" & txtIDTributacaoPorEstado.Text, , adSearchBackward
                                If Not rstTributacaoPorEstado.EOF Then
                                   If MsgBox("Tributação por Estado já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !ID_UFDestino = comboUFDestino.ID
                            !ID_UFOrigem = comboUFOrigem.ID
                            !PorcentagemICMS = CDbl(IIf(Trim(txtPorcentagemICMS.Text) = vbNullString, "0", txtPorcentagemICMS.Text))
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewTributacaoPorEstado
        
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
                             If TypeOf Controles Is Combo Then Controles.ID = 0
                        Next
                        comboUFDestino.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstTributacaoPorEstado.RecordCount
        S_ShotCutKeyBaseboard rstTributacaoPorEstado.AbsolutePosition, rstTributacaoPorEstado.RecordCount, Me
        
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
        
        With rstTributacaoPorEstado
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDTributacaoPorEstado.Text = !ID_Tributacao
                          comboUFDestino.ID = IIf(IsNull(!ID_UFDestino), 0, !ID_UFDestino)
                          comboUFOrigem.ID = IIf(IsNull(!ID_UFOrigem), 0, !ID_UFOrigem)
                          txtPorcentagemICMS.Text = Format(IIf(IsNull(!PorcentagemICMS), 0, !PorcentagemICMS), cMaskCurrency)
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

Private Function FTributacaoPorEstado(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "UFDestino"
                    With comboUFDestino
                         If .ID = 0 Then
                            S_ErroBox "Não foi informado o Estado de Destino.", _
                                      "Informe um estado para Destino+.", _
                                      "Validação - Estado de Destino"
                            Flag = False
                         End If
                    End With
               Case "UFOrigem"
                    With comboUFOrigem
                         If .ID = 0 Then
                            S_ErroBox "Não foi informado o Estado de Origem.", _
                                      "Informe um estado para Origem.", _
                                      "Validação - Estado de Destino"
                            Flag = False
                         End If
                    End With
               Case "TributacaoPorEstado"
                    If Trim(txtPorcentagemICMS.Text) = vbNullString Then
                       S_ErroBox "A Porcentagem do Estado não foi preenchida...", _
                                 "Informe a porcentagem (%) para a Tributação por Estado que deseja.", _
                                 "Validação de Campo - Tributação por Estado."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "UFDestino": comboUFDestino.SetFocus
                  Case "UFOrigem": comboUFOrigem.SetFocus
                  Case "TributacaoPorEstado": txtPorcentagemICMS.SetFocus
           End Select
        End If
        
        FTributacaoPorEstado = Flag
        S_EndOFMessage
End Function

Private Sub comboUFDestino_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTributacaoPorEstado("UFDestino") Then comboUFOrigem.SetFocus
        End If
End Sub

Private Sub comboUFOrigem_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTributacaoPorEstado("UFOrigem") Then txtPorcentagemICMS.SetFocus
        End If
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 1
                        .PassVarWhoParameters = "SystemTabela_Estado|ID_Estado/Sigla/Estado|ID_Estado/Sigla/Estado|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboUFDestino"
                    Case 0
                        .PassVarWhoParameters = "SystemTabela_Estado|ID_Estado/Sigla/Estado|ID_Estado/Sigla/Estado|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboUFOrigem"
             End Select
            .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniToShowShortcutKeyboardKeys Then
           Select Case KeyCode
                  Case vbKeyF3: SToKeyPress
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
                                  Case 0: comboUFDestino.SetFocus
                                  Case 1: ListViewTributacaoPorEstado.SetFocus
                                  Case Else
                                         Let CountControl = 0
                                         comboUFDestino.SetFocus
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
        
        S_Message "Janela da Tabela de Tributação por Estado..."
                  Let VersaoWin = "V1.0.0.1 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela de Tributação por Estado", "Tributação por Estado.", True, True
                  S_BackColor Me
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_TabelaTributacaoPorEstado") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Estado") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewTributacaoPorEstado = "Select * " & _
                                                   "From Faturamento_TabelaTributacaoPorEstado " & _
                                                   "Where ((Faturamento_TabelaTributacaoPorEstado.FlagExclusao)=False)"
                                            
        S_Message "Carregando combo..."
                  Dim rstComboEstado As New ADODB.Recordset
                  Dim SqlViewEstado As String
                  
                  Let SqlViewEstado = "SPSystem_ReturnTabelaEstado"
                  Set rstComboEstado = CreateObject("ADODB.RecordSet")
                  Set rstComboEstado.ActiveConnection = CnnConexao
                  rstComboEstado.Open SqlViewEstado, , adOpenForwardOnly, adLockReadOnly
                  With rstComboEstado
                       If .RecordCount > 0 Then .MoveFirst
                       comboUFDestino.DataArray = .GetRows(.RecordCount)
                       If .RecordCount > 0 Then .MoveFirst
                       comboUFOrigem.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboEstado = Nothing
                  End With
        
        S_Message "Abrindo banco de dados..."
                  Set rstTributacaoPorEstado = CreateObject("ADODB.RecordSet")
                  Set rstTributacaoPorEstado.ActiveConnection = CnnConexao
                  rstTributacaoPorEstado.Open SqlViewTributacaoPorEstado, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstTributacaoPorEstado.AbsolutePosition, rstTributacaoPorEstado.RecordCount, Me
                  Let pRecordCountActual = rstTributacaoPorEstado.RecordCount
                  SListViewTributacaoPorEstado
        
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
        'on error Resume Next
        
        rstTributacaoPorEstado.Close
        Set rstTributacaoPorEstado = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewTributacaoPorEstado_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewTributacaoPorEstado, ColumnHeader.Index - 1
End Sub

Private Sub ListViewTributacaoPorEstado_DblClick()
        SViewTributacaoPorEstado
End Sub

Private Sub ListViewTributacaoPorEstado_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewTributacaoPorEstado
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
        S_Message "Ativando auto busca pelo ID do TributacaoPorEstado..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstTributacaoPorEstado
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Tributacao=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtPorcentagemICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtPorcentagemICMS_GotFocus()
        With txtPorcentagemICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPorcentagemICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPorcentagemICMS_LostFocus()
        txtPorcentagemICMS.BackColor = IniColorLostFocus
End Sub
