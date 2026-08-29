VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasMaoDeObra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Mao-de-Obra"
   ClientHeight    =   7740
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12150
   Icon            =   "Vendas_CadastroMaoDeObra.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7740
   ScaleWidth      =   12150
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   0
      ScaleHeight     =   255
      ScaleWidth      =   7695
      TabIndex        =   26
      Top             =   7320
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":030A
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":65A0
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":69E2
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":8B0C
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":994E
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
      Height          =   6015
      Left            =   10560
      ScaleHeight     =   6015
      ScaleWidth      =   1815
      TabIndex        =   15
      Top             =   960
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   16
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":F560
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   17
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":1126A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   18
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":120BC
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   19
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":123D6
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   20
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":12828
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   21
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":1310A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   22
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":13269
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   23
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":13EBB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   24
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":14B0D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   25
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
         Picture         =   "Vendas_CadastroMaoDeObra.frx":1575F
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   120
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   12
      Top             =   2040
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame frameMaoDeObra 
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
      Height          =   6015
      Left            =   60
      TabIndex        =   5
      Top             =   960
      Width           =   10335
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2985
         MaxLength       =   50
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição da mão de obra."
         Top             =   840
         Width           =   6975
      End
      Begin VB.TextBox vrtIDMaoDeObra 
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
         Left            =   7200
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   7
         Top             =   240
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2985
         MaxLength       =   10
         TabIndex        =   0
         ToolTipText     =   "Informe o Código para Mão de Obra"
         Top             =   480
         Width           =   1215
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H00000080&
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
         Left            =   8160
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2970
         MaxLength       =   12
         TabIndex        =   2
         Text            =   "0,00"
         ToolTipText     =   "Informe o valor da mão de Obra."
         Top             =   1200
         Width           =   1215
      End
      Begin SimpleCombo.Combo ComboUnidade 
         Height          =   315
         Left            =   7965
         TabIndex        =   3
         ToolTipText     =   "Informe a unidade de medida"
         Top             =   1200
         Width           =   2055
         _ExtentX        =   3625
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
      Begin MSComctlLib.ListView ListViewMaoDeObra 
         Height          =   4215
         Left            =   120
         TabIndex        =   4
         Top             =   1680
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   7435
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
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
      Begin VB.Label LabelOrcamento 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade de Medida:"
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
         Index           =   11
         Left            =   6000
         TabIndex        =   11
         Top             =   1200
         Width           =   1845
      End
      Begin VB.Label LabMaoDeObra 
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
         Left            =   1785
         TabIndex        =   10
         Top             =   840
         Width           =   1140
      End
      Begin VB.Label LabMaoDeObra 
         Appearance      =   0  'Flat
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
         Index           =   1
         Left            =   2100
         TabIndex        =   9
         Top             =   480
         Width           =   825
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "Vendas_CadastroMaoDeObra.frx":163B1
         Top             =   360
         Width           =   480
      End
      Begin VB.Label LabMaoDeObra 
         Appearance      =   0  'Flat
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
         Index           =   8
         Left            =   2400
         TabIndex        =   8
         Top             =   1200
         Width           =   525
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   12150
      _ExtentX        =   21431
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
      Picture         =   "Vendas_CadastroMaoDeObra.frx":166BB
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   -120
      X2              =   12480
      Y1              =   7080
      Y2              =   7080
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10560
      TabIndex        =   14
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7320
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Vendas_CadastroMaoDeObra.frx":166D7
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "VendasMaoDeObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMaoDeObra As New ADODB.Recordset
Dim SqlViewMaoDeObra As String
Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiMaoDeObraID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "MAO_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "MAO_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "MAO_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "MAO_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "MAO_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "MAO_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "MAO_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "MAO_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "MAO_NEW")

End Function

Private Sub SCombos()
        Dim rstUnidadeDeMedida As New ADODB.Recordset
        Dim sqlUnidadeDeMedida As String
        
        Let sqlUnidadeDeMedida = IIf(IniToShowComboCode, "SPVendas_CboTabelaUnidadeDeMedidas_Code", "SPVendas_CboTabelaUnidadeDeMedidas")
        Set rstUnidadeDeMedida = CreateObject("ADODB.RecordSet")
        Set rstUnidadeDeMedida.ActiveConnection = CnnConexao
        rstUnidadeDeMedida.Open sqlUnidadeDeMedida, , adOpenForwardOnly, adLockReadOnly

        S_Message "Carregando combo de Unidade..."
                With rstUnidadeDeMedida
                     If .RecordCount > 0 Then
                        .MoveLast: .MoveFirst
                        ComboUnidade.DataArray = .GetRows(.RecordCount)
                     End If
                     .Close
                     Set rstUnidadeDeMedida = Nothing
                End With

         S_EndOFMessage
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstMaoDeObra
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
            .PassVarWhoTable = "MaoDeObra"
            .PassVarWhoOrder = "Codigo|MaoDeObra"
            .PassVarWhoTitule = "Relatório de Mão de Obra"
            .PassVarWhoCheck = "Selecione aqui todas as Mão de Obra"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroMaoDeObra_Code", "SPVendas_ReturnCadastroMaoDeObra")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_MaoDeObra"
            .Show
        End With
End Sub

Private Sub SViewMaoDeObra()
        Dim Criterio As String

        Let Criterio = "ID_MaoDeObra=" & Trim(Mid((ListViewMaoDeObra.SelectedItem.Key), 4, Len(ListViewMaoDeObra.SelectedItem.Key) - 3))
        With rstMaoDeObra
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewMaoDeObra()
        S_Message "Carregando Consulta..."
                  Dim rstListViewMaoDeObra As New ADODB.Recordset
                  Dim cmdListViewMaoDeObra As New ADODB.Command
                  
                  Set cmdListViewMaoDeObra.ActiveConnection = CnnConexao
                      cmdListViewMaoDeObra.CommandText = "SPVendas_ListViewCadastroMaoDeObra"
                  Set rstListViewMaoDeObra = cmdListViewMaoDeObra.Execute(, Array(EmpresaID), adCmdStoredProc)

        S_Message "Cria o cabecalho..."
                    With ListViewMaoDeObra
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 1100, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 5000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Valor", 1500, lvwColumnRight
                           .ColumnHeaders.Add , , "Unid. Medida", 1500, lvwColumnCenter
                     End With

        S_Message "Carga de registro..."
                  With rstListViewMaoDeObra
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiMaoDeObraID = ListViewMaoDeObra.ListItems.Add(, "ID" & Str(!ID_MaoDeObra), !ID_MaoDeObra)
                                   LiMaoDeObraID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiMaoDeObraID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiMaoDeObraID.SubItems(3) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                   LiMaoDeObraID.SubItems(4) = IIf(IsNull(!Sigla), vbNullString, !Sigla)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewMaoDeObra.Close
        Set rstListViewMaoDeObra = Nothing
        S_ListViewColor Me, ListViewMaoDeObra, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstMaoDeObra, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstMaoDeObra, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstMaoDeObra, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstMaoDeObra, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_CadastroMaoDeObras|ID_MaoDeObra/Codigo/Descricao|ID_MaoDeObra/Codigo/Descricao|1|2"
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

        If Trim(vrtIDMaoDeObra.Text) = vbNullString Then
           S_ErroBox "Sem Mão de Obra ativa...", "Para poder excluir é necessário que a Mão de obra esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir esta Mão de Obra ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_CadastroMaoDeObras", vrtIDMaoDeObra.Text, "MaoDeObra") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     
                     rstMaoDeObra.Close
                     Set rstMaoDeObra = CreateObject("ADODB.RecordSet")
                     Set rstMaoDeObra.ActiveConnection = CnnConexao
                     rstMaoDeObra.Open SqlViewMaoDeObra, , adOpenKeyset, adCmdTable
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewMaoDeObra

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
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo dos dados para gravação..."
                If Not FMaoDeObra("Codigo") Then Exit Sub
                If Not FMaoDeObra("Descricao") Then Exit Sub
                If Not FMaoDeObra("Valor") Then Exit Sub
                    
        S_Message "Gravando..."
                   With rstMaoDeObra
                        If Trim(vrtIDMaoDeObra.Text) = vbNullString Then
                           .AddNew
                        Else
                           .Find "ID_MaoDeObra=" & vrtIDMaoDeObra.Text, , adSearchBackward
                           If Not .EOF Then
                              If MsgBox("Mão De Obra já existe. Deseja altera-la?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                              rstMaoDeObra.AddNew
                           End If
                        End If
                
                        !ID_Empresa = EmpresaID
                        !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                        !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                        !Valor = CDbl(IIf(Trim(txtValor.Text) = vbNullString, "0", txtValor.Text))
                        !ID_UnidadeMedida = ComboUnidade.ID
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                    End With
                    MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                    SListViewMaoDeObra
                    SPosicionamento
        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
   Select Case F_Err(Err.Number, "SToSave", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToNew()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If

        Dim Controles As Control
        
        S_Message "Limpando campos para novas entradas..."
                  For Each Controles In Me.Controls
                      If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                  Next
                  ComboUnidade.ID = 0
                  
                  If IniToShowNewCode Then txtCodigo.Text = F_NextCode("Vendas_CadastroMaoDeObras", "Codigo")
                  txtCodigo.SetFocus
        
        S_ShotCutKeyBaseboard rstMaoDeObra.AbsolutePosition, rstMaoDeObra.RecordCount, Me

        S_EndOFMessage
        Exit Sub

errGoSToNew:
   Select Case F_Err(Err.Number, "SToNew", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToLoad()
  
        On Error GoTo errGoSToLoad

        SToNew
        
        With rstMaoDeObra
               If .BOF Then Exit Sub
               If .EOF Then Exit Sub
                
               vrtIDMaoDeObra.Text = !ID_MaoDeObra
               If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
               If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
               If Not IsNull(!Valor) Then txtValor.Text = Format(!Valor, cMaskCurrency)
               If Not IsNull(!ID_UnidadeMedida) Then ComboUnidade.ID = !ID_UnidadeMedida
        End With
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
   Select Case F_Err(Err.Number, "SToLoad", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Function FMaoDeObra(argFields As String)
        Dim Flag As Boolean
        Let Flag = True

        Select Case argFields
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "O Código não foi informado.", _
                                 "Informe o Código.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "Mão de Obra não foi informada. ", _
                                 "Informe a Mão de Obra.", _
                                 "Validação de Campo"
                        Flag = False
                    End If
               Case "Valor"
                    If Trim(txtValor.Text) = vbNullString Then
                       S_ErroBox "O Valor não foi informado.", _
                                 "Informe o Valor.", _
                                 "Validação de Campos"
                          Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case argFields
                  Case "Codigo": txtCodigo.SetFocus
                  Case "Descricao": txtDescricao.SetFocus
                  Case "Valor": txtValor.SetFocus
           End Select
        End If
        FMaoDeObra = Flag
        
        S_EndOFMessage
End Function

Private Sub ComboUnidade_KeyPress(KeyAscii As Integer)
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
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "MAO_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "MAO_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "MAO_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "MAO_SAVE") Then SToSave
                   Case vbKeyF8: If F_Password(IDUsuario, "MAO_NEW") Then SToNew
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "MAO_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "MAO_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "MAO_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "MAO_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
    
        On Error GoTo errGoForm_Load

        S_Message "Janela do Cadastro de Mão de Obra..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Mão de Obra", "Mão de Obra", True, True
                  vrtIDMaoDeObra.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroMaoDeObras") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewMaoDeObra = "Select * From Vendas_CadastroMaoDeObras " & _
                                         "Where (((Vendas_CadastroMaoDeObras.FlagExclusao)=False) and ((Vendas_CadastroMaoDeObras.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo banco de dados..."
                  Set rstMaoDeObra = CreateObject("ADODB.RecordSet")
                  Set rstMaoDeObra.ActiveConnection = CnnConexao
                  rstMaoDeObra.Open SqlViewMaoDeObra, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstMaoDeObra.AbsolutePosition, rstMaoDeObra.RecordCount, Me
                  Let pRecordCountActual = rstMaoDeObra.RecordCount
                  SCombos
                  SListViewMaoDeObra

        S_Message "Posicionamento de registro..."
                  SPosicionamento


        S_Senha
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

        rstMaoDeObra.Close
        Set rstMaoDeObra = Nothing
End Sub

Private Sub ListViewMaoDeObra_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewMaoDeObra, ColumnHeader.Index - 1
End Sub

Private Sub ListViewMaoDeObra_DblClick()
        SViewMaoDeObra
End Sub

Private Sub ListViewMaoDeObra_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewMaoDeObra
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
        S_Message "Ativando auto busca pelo ID do MaoDeObra..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstMaoDeObra
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_MaoDeObra=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtValor_GotFocus()
        With txtValor
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FMaoDeObra("Valor") Then ComboUnidade.SetFocus
        End If
End Sub

Private Sub txtValor_LostFocus()
        txtValor.BackColor = IniColorLostFocus
End Sub


Private Sub txtCodigo_GotFocus()
        With txtCodigo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FMaoDeObra("Codigo") Then
              With rstMaoDeObra
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       .Find "Codigo=" & txtCodigo.Text
                       If Not .EOF Then SToLoad
                    End If
              End With
              txtDescricao.SetFocus
           End If
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = VersaoWin & "  " & txtDescricao.Text
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FMaoDeObra("Descricao") Then
              With rstMaoDeObra
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       .Find "Descricao='" & txtDescricao.Text & "'"
                       If Not .EOF Then SToLoad
                    End If
              End With
              txtValor.SetFocus
           End If
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub



