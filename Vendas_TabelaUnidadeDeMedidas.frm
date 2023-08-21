VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasTabelaUnidadeDeMedidas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Unidades de Medidas"
   ClientHeight    =   7125
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10320
   Icon            =   "Vendas_TabelaUnidadeDeMedidas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7125
   ScaleWidth      =   10320
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   120
      ScaleHeight     =   255
      ScaleWidth      =   7695
      TabIndex        =   26
      Top             =   6720
      Width           =   7695
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Esc_Sair"
         Height          =   195
         Index           =   11
         Left            =   6660
         TabIndex        =   32
         ToolTipText     =   "Encerra a janela de lançamento."
         Top             =   0
         Width           =   630
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   9
         Left            =   5220
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":08CA
         Stretch         =   -1  'True
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F8_Novo"
         Height          =   195
         Index           =   10
         Left            =   5580
         TabIndex        =   31
         ToolTipText     =   "Limpa as campos para um novo lançamento."
         Top             =   0
         Width           =   660
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   0
         Left            =   4020
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":6B60
         Stretch         =   -1  'True
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F7_Gravar"
         Height          =   195
         Index           =   9
         Left            =   4380
         TabIndex        =   30
         ToolTipText     =   "Grava ou Altera um lançamento."
         Top             =   0
         Width           =   750
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   7
         Left            =   2820
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":6FA2
         Stretch         =   -1  'True
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F6_Excluir"
         Height          =   195
         Index           =   8
         Left            =   3180
         TabIndex        =   29
         ToolTipText     =   "Exclui um Lançamento."
         Top             =   0
         Width           =   735
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   6
         Left            =   1380
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":90CC
         Stretch         =   -1  'True
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F5_Pesquisa"
         Height          =   195
         Index           =   7
         Left            =   1740
         TabIndex        =   28
         ToolTipText     =   "Abre a janela de pesquisa."
         Top             =   0
         Width           =   915
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   5
         Left            =   0
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":9F0E
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F4_Relatórios"
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   27
         ToolTipText     =   "Abre as opçõe de relatórios."
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5535
      Left            =   8880
      ScaleHeight     =   5535
      ScaleWidth      =   1335
      TabIndex        =   14
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   15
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":FB20
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   720
         TabIndex        =   16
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":10772
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   -120
         TabIndex        =   17
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":113C4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Pesquisa"
         Top             =   1920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Pesquisar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":130CE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   2640
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":13F20
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":1423A
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":1468C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Borracha - Limpa campos da Tela"
         Top             =   4080
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Limpar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":14F6E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   23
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":153C0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   24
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":16012
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   0
         TabIndex        =   25
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1296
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
         Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":16C64
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameUnidadeDeMedidas 
      Height          =   5415
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   960
      Width           =   8895
      Begin SimpleCombo.Combo ComboSimNao 
         Height          =   315
         Left            =   7560
         TabIndex        =   11
         Top             =   600
         Width           =   1215
         _ExtentX        =   2143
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
      Begin VB.TextBox txtSigla 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   5370
         MaxLength       =   3
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Informe a Sigla da Unidade de Medida."
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtUnidadeDeMedidas 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1200
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         ToolTipText     =   "Informe a descrição da Unidade de Medida."
         Top             =   600
         Width           =   3495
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
         Left            =   3480
         MaxLength       =   20
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDUnidadeDeMedidas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0F0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   6
         TabIndex        =   4
         ToolTipText     =   "Código següêncial automático."
         Top             =   240
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewUnidadeDeMedidas 
         Height          =   4335
         Left            =   1200
         TabIndex        =   2
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   960
         Width           =   7575
         _ExtentX        =   13361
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
         BackColor       =   16777215
         Appearance      =   0
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fraciona:"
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
         Left            =   6720
         TabIndex        =   10
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   630
         Width           =   840
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Sigla:"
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
         Left            =   4800
         TabIndex        =   9
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   630
         Width           =   510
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
         Left            =   150
         TabIndex        =   8
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   630
         Width           =   1095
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
         Left            =   300
         TabIndex        =   5
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   270
         Width           =   825
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   10320
      _ExtentX        =   18203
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
      Picture         =   "Vendas_TabelaUnidadeDeMedidas.frx":16DC3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   8760
      TabIndex        =   13
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6720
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
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   10440
      X2              =   0
      Y1              =   6600
      Y2              =   6600
   End
End
Attribute VB_Name = "VendasTabelaUnidadeDeMedidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstUnidadeDeMedidas As New ADODB.Recordset
Dim SqlViewUnidadeDeMedidas As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiUnidadeDeMedidasID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstUnidadeDeMedidas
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
          S_Reports "rpVendasTabelaUnidadeDeMedida.rpt", "Vendas_TabelaUnidadeDeMedidas", cOpcaoDireta, IIf(Trim(txtIDUnidadeDeMedidas.Text) = vbNullString, 0, txtIDUnidadeDeMedidas.Text)
          S_EndOFMessage
End Sub

Private Sub SViewUnidadeDeMedidas()
        Dim Criterio As String

        Let Criterio = "ID_UnidadeDeMedidas=" & Trim(Mid((ListViewUnidadeDeMedidas.SelectedItem.Key), 4, Len(ListViewUnidadeDeMedidas.SelectedItem.Key) - 3))

        With rstUnidadeDeMedidas
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewUnidadeDeMedidas()
        S_Message "Carregando Consulta..."
                  Dim rstListViewUnidadeDeMedidas As New ADODB.Recordset
                  Dim SqlViewListViewUnidadeDeMedidas As String

                  Let SqlViewListViewUnidadeDeMedidas = "SPVendas_ListViewTabelaUnidadeDeMedidas"
                  Set rstListViewUnidadeDeMedidas = CreateObject("ADODB.RecordSet")
                  Set rstListViewUnidadeDeMedidas.ActiveConnection = CnnConexao
                  rstListViewUnidadeDeMedidas.Open SqlViewListViewUnidadeDeMedidas, , adOpenForwardOnly, adLockReadOnly

        S_Message "Cria o cabecalho..."
                    With ListViewUnidadeDeMedidas
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
                           .ColumnHeaders.Add , , "Sigla", 1700, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 4200, lvwColumnLeft
                           .ColumnHeaders.Add , , "Fraciona", 800, lvwColumnCenter
                     End With

        S_Message "Carga de registro..."
                  With rstListViewUnidadeDeMedidas
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiUnidadeDeMedidasID = ListViewUnidadeDeMedidas.ListItems.Add(, "ID" & Str(!ID_UnidadeDeMedidas), !ID_UnidadeDeMedidas)
                                   LiUnidadeDeMedidasID.SubItems(1) = F_Zero(CStr(IIf(IsNull(!ID_UnidadeDeMedidas), 0, !ID_UnidadeDeMedidas)), 4)
                                   LiUnidadeDeMedidasID.SubItems(2) = IIf(IsNull(!Sigla), vbNullString, !Sigla)
                                   LiUnidadeDeMedidasID.SubItems(3) = IIf(IsNull(!UnidadeDeMedidas), vbNullString, !UnidadeDeMedidas)
                                   LiUnidadeDeMedidasID.SubItems(4) = IIf(IsNull(!Fraciona), vbNullString, !Fraciona)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewUnidadeDeMedidas.Close
        Set rstListViewUnidadeDeMedidas = Nothing
        S_ListViewColor Me, ListViewUnidadeDeMedidas, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstUnidadeDeMedidas, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstUnidadeDeMedidas, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstUnidadeDeMedidas, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstUnidadeDeMedidas, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_TabelaUnidadeDeMedidas|ID_UnidadeDeMedidas/UnidadeDeMedidas|ID_UnidadeDeMedidas/UnidadeDeMedidas|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        If Trim(txtIDUnidadeDeMedidas.Text) = vbNullString Then
           S_ErroBox "Sem Unidade de Medida ativa...", "Para poder excluir é necessário que a Unidade de Medida esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir esta Unidade de Medida ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_TabelaUnidadeDeMedidas", txtIDUnidadeDeMedidas.Text, "UnidadeDeMedidas") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewUnidadeDeMedidas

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
        On Error GoTo errGoSToSave

        S_Message "Consistindo  dados para gravação..."
                    If Not FUnidadeDeMedidas("Sigla") Then Exit Sub
                    If Not FUnidadeDeMedidas("UnidadeDeMedidas") Then Exit Sub

        S_Message "Gravando..."
                    With rstUnidadeDeMedidas
                           If Trim(txtIDUnidadeDeMedidas.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_UnidadeDeMedidas=" & txtIDUnidadeDeMedidas.Text, , adSearchBackward
                                If Not rstUnidadeDeMedidas.EOF Then
                                   If MsgBox("Unidade de Medida já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If

                            !ID_Empresa = EmpresaID
                            !Sigla = IIf(Trim(txtSigla.Text) = vbNullString, Null, txtSigla.Text)
                            !UnidadeDeMedidas = IIf(Trim(txtUnidadeDeMedidas.Text) = vbNullString, Null, txtUnidadeDeMedidas.Text)
                            !ID_Fraciona = ComboSimNao.ID
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewUnidadeDeMedidas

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

        On Error GoTo errGoSToNew

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        txtUnidadeDeMedidas.SetFocus

        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstUnidadeDeMedidas.RecordCount
        S_ShotCutKeyBaseboard rstUnidadeDeMedidas.AbsolutePosition, rstUnidadeDeMedidas.RecordCount, Me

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
        On Error GoTo errGoSToLoad

        SToNew

        With rstUnidadeDeMedidas
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtIDUnidadeDeMedidas.Text = !ID_UnidadeDeMedidas
                          txtUnidadeDeMedidas.Text = IIf(IsNull(!UnidadeDeMedidas), vbNullString, !UnidadeDeMedidas)
                          txtSigla.Text = IIf(IsNull(!Sigla), vbNullString, !Sigla)
                          ComboSimNao.ID = IIf(IsNull(!ID_Fraciona), 0, !ID_Fraciona)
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

Private Function FUnidadeDeMedidas(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "UnidadeDeMedidas"
                    If Trim(txtUnidadeDeMedidas.Text) = vbNullString Then
                       S_ErroBox "A Unidade de Medida não foi preenchida...", _
                                 "Informe o código da Unidade de Medida que deseja.", _
                                 "Validação de Campo - Unidade de Medida."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "UnidadeDeMedidas": txtUnidadeDeMedidas.SetFocus
           End Select
        End If

        FUnidadeDeMedidas = Flag
        S_EndOFMessage
End Function

Private Sub ComboSimNao_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboSimNao_KeyPress(KeyAscii As Integer)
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
                                    Case 0: txtUnidadeDeMedidas.SetFocus
                                    Case 1: ListViewUnidadeDeMedidas.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtUnidadeDeMedidas.SetFocus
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

        S_Message "Janela da Tabela de Unidade de Medida..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela de Unidade de Medida", "Unidade de Medida", True, True
                  txtIDUnidadeDeMedidas.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_TabelaUnidadeDeMedidas") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewUnidadeDeMedidas = "Select * " & _
                                                "From Vendas_TabelaUnidadeDeMedidas " & _
                                                      "Where (((Vendas_TabelaUnidadeDeMedidas.FlagExclusao)=False) and ((Vendas_TabelaUnidadeDeMedidas.ID_Empresa)=" & EmpresaID & ")) " & _
                                                      "Order By Vendas_TabelaUnidadeDeMedidas.UnidadeDeMedidas"

        S_Message "Abrindo banco de dados..."
                  Set rstUnidadeDeMedidas = CreateObject("ADODB.RecordSet")
                  Set rstUnidadeDeMedidas.ActiveConnection = CnnConexao
                  rstUnidadeDeMedidas.Open SqlViewUnidadeDeMedidas, , adOpenKeyset, adCmdTable

        S_Message "Carregando combo..."
                  Dim rstTabelaCbo_SimNao As New ADODB.Recordset
                  Dim SqlTabelaCbo_SimNao As String

                  Let SqlTabelaCbo_SimNao = "SystemTabelaCbo_SimNao"
                  Set rstTabelaCbo_SimNao = CreateObject("ADODB.RecordSet")
                  Set rstTabelaCbo_SimNao.ActiveConnection = CnnConexao
                  rstTabelaCbo_SimNao.Open SqlTabelaCbo_SimNao, , adOpenForwardOnly, adLockReadOnly
                  With rstTabelaCbo_SimNao
                       If .RecordCount > 0 Then .MoveFirst
                       ComboSimNao.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstTabelaCbo_SimNao = Nothing
                  End With

        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstUnidadeDeMedidas.AbsolutePosition, rstUnidadeDeMedidas.RecordCount, Me
                  Let pRecordCountActual = rstUnidadeDeMedidas.RecordCount
                  SListViewUnidadeDeMedidas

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

        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)

        If IniRegisterRecordAny And lSave Then SToSave

        rstUnidadeDeMedidas.Close
        Set rstUnidadeDeMedidas = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewUnidadeDeMedidas_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewUnidadeDeMedidas, ColumnHeader.Index - 1
End Sub

Private Sub ListViewUnidadeDeMedidas_DblClick()
        SViewUnidadeDeMedidas
End Sub

Private Sub ListViewUnidadeDeMedidas_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewUnidadeDeMedidas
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
               Case "keyPreviuos": SToPreviousRegister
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
               Case 10: SToExit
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
        S_Message "Ativando auto busca pelo ID do UnidadeDeMedidas..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstUnidadeDeMedidas
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_UnidadeDeMedidas=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtUnidadeDeMedidas_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtUnidadeDeMedidas_GotFocus()
        With txtUnidadeDeMedidas
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        S_LockButton Me, True
End Sub

Private Sub txtUnidadeDeMedidas_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FUnidadeDeMedidas("UnidadeDeMedidas") Then
               With rstUnidadeDeMedidas
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "UnidadeDeMedidas='" & txtUnidadeDeMedidas.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            txtSigla.SetFocus
        End If
End Sub

Private Sub txtUnidadeDeMedidas_LostFocus()
        txtUnidadeDeMedidas.BackColor = IniColorLostFocus
End Sub

Private Sub txtSigla_Change()
        Me.Caption = VersaoWin & "  " & txtSigla.Text & "-" & txtUnidadeDeMedidas.Text
        Let lSave = True: S_Buttom "IO", lSave, Me
         S_LockButton Me, True
End Sub

Private Sub txtSigla_GotFocus()
        With txtSigla
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSigla_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboSimNao.SetFocus
End Sub

Private Sub txtSigla_LostFocus()
        txtSigla.BackColor = IniColorLostFocus
End Sub

