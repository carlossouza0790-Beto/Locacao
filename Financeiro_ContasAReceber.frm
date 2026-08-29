VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FinanceiroContasAReceber 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Contas a Receber"
   ClientHeight    =   8310
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14910
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   14910
   Begin VB.Frame FrameContas 
      Height          =   7815
      Left            =   120
      TabIndex        =   17
      Top             =   0
      Width           =   13695
      Begin MSComCtl2.MonthView MonthViewContas 
         Height          =   7590
         Left            =   120
         TabIndex        =   18
         Top             =   120
         Width           =   4950
         _ExtentX        =   8731
         _ExtentY        =   13388
         _Version        =   393216
         ForeColor       =   0
         BackColor       =   12582912
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MonthRows       =   2
         MonthBackColor  =   16777215
         StartOfWeek     =   118030337
         TitleBackColor  =   12632256
         TitleForeColor  =   65535
         TrailingForeColor=   8388608
         CurrentDate     =   38610
      End
      Begin MSComctlLib.ListView ListViewHoje 
         Height          =   2800
         Left            =   5115
         TabIndex        =   19
         Top             =   940
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   4921
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         Appearance      =   0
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
      Begin MSComctlLib.ListView ListViewAmanha 
         Height          =   3140
         Left            =   5115
         TabIndex        =   20
         Top             =   4560
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   5530
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         AllowReorder    =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         Appearance      =   0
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
      Begin VB.Label LabelHoje 
         BackColor       =   &H00C0C0C0&
         Caption         =   " Hoje:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   5115
         TabIndex        =   24
         Top             =   120
         Width           =   3015
      End
      Begin VB.Label LabelAmanha 
         BackColor       =   &H00C0C0C0&
         Caption         =   " Amanhã:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   5115
         TabIndex        =   23
         Top             =   3760
         Width           =   3015
      End
      Begin VB.Label LabelTotalHoje 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   7980
         TabIndex        =   22
         Top             =   120
         Width           =   5655
      End
      Begin VB.Label LabelTotalAmanha 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         Caption         =   "0,00"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   8100
         TabIndex        =   21
         Top             =   3765
         Width           =   5535
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7695
      Left            =   13920
      ScaleHeight     =   7695
      ScaleWidth      =   975
      TabIndex        =   0
      Top             =   0
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   1
         ToolTipText     =   "Ir para o próximo Orçamento."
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
         Picture         =   "Financeiro_ContasAReceber.frx":0000
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   2
         ToolTipText     =   "Ir para a último Orçamento."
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
         Picture         =   "Financeiro_ContasAReceber.frx":0C52
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Relatórios"
         Top             =   1080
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
         Picture         =   "Financeiro_ContasAReceber.frx":18A4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa"
         Top             =   1800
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
         Picture         =   "Financeiro_ContasAReceber.frx":74C6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Exclusão do Orçamento."
         Top             =   2520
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
         Picture         =   "Financeiro_ContasAReceber.frx":8318
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um Orçamento."
         Top             =   3120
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
         Picture         =   "Financeiro_ContasAReceber.frx":A452
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Incluir um  novo Orçamento."
         Top             =   3840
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
         Picture         =   "Financeiro_ContasAReceber.frx":A8A4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Limpa locias especificos do orcamento."
         Top             =   4440
         Visible         =   0   'False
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
         Picture         =   "Financeiro_ContasAReceber.frx":10B4A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Ir para o primeiro Orçamento."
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
         Picture         =   "Financeiro_ContasAReceber.frx":10F9C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Voltar para o Orçamento anterior."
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
         Picture         =   "Financeiro_ContasAReceber.frx":11BEE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   11
         ToolTipText     =   "Sair do Orçamento."
         Top             =   5160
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
         Picture         =   "Financeiro_ContasAReceber.frx":12840
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   11
         Left            =   0
         TabIndex        =   12
         ToolTipText     =   "Calculadora."
         Top             =   5880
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
         Picture         =   "Financeiro_ContasAReceber.frx":12C92
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "ReCalcular os valores do Orçamento."
         Top             =   6480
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
         Picture         =   "Financeiro_ContasAReceber.frx":12FAC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   13
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Enviar orçamento via e-mail."
         Top             =   7080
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
         Picture         =   "Financeiro_ContasAReceber.frx":13886
         BackColor       =   14215660
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   495
      Index           =   14
      Left            =   120
      TabIndex        =   25
      ToolTipText     =   "Ir para o primeiro Orçamento."
      Top             =   7800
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
      Picture         =   "Financeiro_ContasAReceber.frx":14160
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   495
      Index           =   15
      Left            =   600
      TabIndex        =   26
      ToolTipText     =   "Voltar para o Orçamento anterior."
      Top             =   7800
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
      Picture         =   "Financeiro_ContasAReceber.frx":14DB2
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   495
      Index           =   16
      Left            =   1080
      TabIndex        =   27
      ToolTipText     =   "Ir para o próximo Orçamento."
      Top             =   7800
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
      Picture         =   "Financeiro_ContasAReceber.frx":15A04
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   495
      Index           =   17
      Left            =   1560
      TabIndex        =   28
      ToolTipText     =   "Ir para a último Orçamento."
      Top             =   7800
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
      Picture         =   "Financeiro_ContasAReceber.frx":16656
      BackColor       =   14215660
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   14880
      Y1              =   7920
      Y2              =   7920
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   12720
      TabIndex        =   16
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7920
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Financeiro_ContasAReceber.frx":172A8
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   14280
      TabIndex        =   15
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   7920
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Financeiro_ContasAReceber.frx":175C2
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "FinanceiroContasAReceber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela de Orçamento..."
                  Let VersaoWin = "V1.0.0.0 Contas a Receber."
                  Me.Left = (GestaoEmpresarial.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  GestaoEmpresarial.Menu_Empresas.Enabled = False
                  
                  S_BackColor Me
                  LabelHoje.BackColor = RGB(146, 198, 226)
                  LabelTotalHoje.BackColor = RGB(146, 198, 226)
                  LabelAmanha.BackColor = RGB(146, 198, 226)
                  LabelTotalAmanha.BackColor = RGB(146, 198, 226)
                  Show
        
'        S_Message "Verificando se existe arquivo..."
'                  If Not F_ResearchTables("Vendas_Orcamentos") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Vendas_OrcamentosEquipamento") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Vendas_OrcamentosMaoDeObras") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Vendas_CadastroObras") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Cadastro_ClientesEmails") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Vendas_ProdutosLocalEstoque") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Faturamento_TabelaCondicoesDePagamento") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("Faturamento_TabelaFormaDePagamento") Then GoTo GoF_ResearchTables
'                  If Not F_ResearchTables("SPFaturamento_CboTabelaTipoNF") Then GoTo GoF_ResearchTables
'
'        S_Message "Estabelecendo conexão com o servidor de dados..."
'                  Let sqlOrcamento = "Select * " & _
'                                     "From Vendas_Orcamentos " & _
'                                     "Where (((Vendas_Orcamentos.FlagExclusao)=False) and ((Vendas_Orcamentos.ID_Empresa)=" & EmpresaID & "))"
'
'                  Let sqlOrcamentoEquipamento = "Select * " & _
'                                                "From Vendas_OrcamentosEquipamento " & _
'                                                "Where (((Vendas_OrcamentosEquipamento.FlagExclusao)=False) and ((Vendas_OrcamentosEquipamento.ID_Empresa)=" & EmpresaID & "))"
'
'                  Let sqlOrcamentoMaoDeObra = "Select * " & _
'                                              "From Vendas_OrcamentosMaoDeObras " & _
'                                              "Where (((Vendas_OrcamentosMaoDeObras.FlagExclusao)=False) and ((Vendas_OrcamentosMaoDeObras.ID_Empresa)=" & EmpresaID & "))"
'
'        S_Message "Abrindo o arquivo de Orçamentos..."
'                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
'                  Set rstOrcamento.ActiveConnection = CnnConexao
'                  rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable
'
'        S_Message "Abrindo o arquivo de Orçamentos Equipamentos..."
'                  Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
'                  Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
'                  rstOrcamentoEquipamento.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable
'
'        S_Message "Abrindo o arquivo de Orçamentos Mão de Obra..."
'                  Set rstOrcamentoMaoDeObra = CreateObject("ADODB.RecordSet")
'                  Set rstOrcamentoMaoDeObra.ActiveConnection = CnnConexao
'                  rstOrcamentoMaoDeObra.Open sqlOrcamentoMaoDeObra, , adOpenKeyset, adCmdTable
'
'        S_Message "Configuraçao local..."
'                  S_LockButton Me, False
'                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
'                  SGradeTitulo
'
'        S_Message "Carregar combos"
'                  SCombos
'
'        S_Message "Lista dos últimos orçamentos e Condições de Pagamento..."
'                  With ListViewUltimoOrcamentos
'                       .ColumnHeaders.Clear
'                       .ListItems.Clear
'                       .ColumnHeaders.Add , , "ID", 0
'                       .ColumnHeaders.Add , , "Nro Orç.", 1000, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Data", 1000, lvwColumnLeft
'                  End With
'
'        S_Message "Posicionamento de registro..."
'                  SPosicionamento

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


