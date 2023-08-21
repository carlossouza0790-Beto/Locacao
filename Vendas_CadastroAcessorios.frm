VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasAcessoriosProdutos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Acessórios"
   ClientHeight    =   8430
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12930
   Icon            =   "Vendas_CadastroAcessorios.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8430
   ScaleWidth      =   12930
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11400
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   39
      Top             =   1200
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   40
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
         Picture         =   "Vendas_CadastroAcessorios.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   41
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
         Picture         =   "Vendas_CadastroAcessorios.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   42
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Imprimir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_CadastroAcessorios.frx":107B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   43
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
         Picture         =   "Vendas_CadastroAcessorios.frx":1278
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   44
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   2640
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_CadastroAcessorios.frx":1481
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   45
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_CadastroAcessorios.frx":1668
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   46
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_CadastroAcessorios.frx":17F3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   47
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
         Picture         =   "Vendas_CadastroAcessorios.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   48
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
         Picture         =   "Vendas_CadastroAcessorios.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   49
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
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
         Picture         =   "Vendas_CadastroAcessorios.frx":1D73
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.Frame FrameProduto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   6735
      Index           =   1
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   11055
      Begin VB.TextBox txtObservacao 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   225
         TabIndex        =   51
         ToolTipText     =   "Informe classificação fiscal"
         Top             =   2880
         Width           =   7935
      End
      Begin VB.TextBox txtAliquotaIBPT 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   29
         ToolTipText     =   "Informe a aliquota de IBPT"
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox TxtValorVenda 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   27
         ToolTipText     =   "Informe o valor de remessa"
         Top             =   2520
         Width           =   2295
      End
      Begin VB.TextBox txtNCM 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7680
         MaxLength       =   10
         TabIndex        =   11
         ToolTipText     =   "Informe o NCM"
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txtDescricaoResumida 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   250
         TabIndex        =   10
         ToolTipText     =   "Informe a Descrição do Acessório"
         Top             =   720
         Width           =   7935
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
         Left            =   240
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1080
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigoBarra 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   8
         ToolTipText     =   "Informe o código de barra."
         Top             =   360
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Left            =   2040
         MaxLength       =   10
         TabIndex        =   7
         ToolTipText     =   "Informe o código do Acessório"
         Top             =   360
         Width           =   2295
      End
      Begin VB.TextBox txtIDComponente 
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
         Left            =   0
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtPeso 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7680
         MaxLength       =   12
         TabIndex        =   5
         ToolTipText     =   "Informe o peso do Equipamento"
         Top             =   2160
         Width           =   2295
      End
      Begin VB.TextBox txtClassificacaoFiscal 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   10
         TabIndex        =   1
         ToolTipText     =   "Informe classificação fiscal"
         Top             =   1800
         Width           =   2295
      End
      Begin TabDlg.SSTab SSTabEquipamentos 
         Height          =   3255
         Left            =   480
         TabIndex        =   2
         Top             =   3360
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   5741
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         ForeColor       =   8421504
         TabCaption(0)   =   "Valores Locação"
         TabPicture(0)   =   "Vendas_CadastroAcessorios.frx":1F67
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FrameFaturamento(1)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Estoque"
         TabPicture(1)   =   "Vendas_CadastroAcessorios.frx":1F83
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FrameEquipamento(2)"
         Tab(1).ControlCount=   1
         Begin VB.Frame FrameEquipamento 
            Caption         =   "Posição de Estoques"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   2535
            Index           =   2
            Left            =   -74760
            TabIndex        =   32
            Top             =   480
            Width           =   9375
            Begin VB.TextBox txtEstoque 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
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
               Left            =   2760
               MaxLength       =   50
               TabIndex        =   35
               ToolTipText     =   "Informe o Estoque total do Acessório"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtDisponivel 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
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
               Left            =   5880
               MaxLength       =   50
               TabIndex        =   34
               ToolTipText     =   "Total Disponivel"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtEmObras 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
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
               Left            =   4320
               MaxLength       =   50
               TabIndex        =   33
               ToolTipText     =   "Total em Obras"
               Top             =   960
               Width           =   1215
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Estoque"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   14
               Left            =   2760
               TabIndex        =   38
               Top             =   720
               Width           =   795
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Disponivel"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   15
               Left            =   5880
               TabIndex        =   37
               Top             =   720
               Width           =   975
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Em Obras"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00404040&
               Height          =   240
               Index           =   16
               Left            =   4320
               TabIndex        =   36
               Top             =   720
               Width           =   930
            End
         End
         Begin VB.Frame FrameFaturamento 
            Caption         =   "Valores para Locação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   2295
            Index           =   1
            Left            =   2280
            TabIndex        =   3
            Top             =   360
            Width           =   5415
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridValores 
               Height          =   1935
               Left            =   120
               TabIndex        =   4
               Top             =   240
               Width           =   5175
               _ExtentX        =   9128
               _ExtentY        =   3413
               _Version        =   393216
               FixedCols       =   0
               FocusRect       =   2
               ScrollBars      =   2
               AllowUserResizing=   1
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
               BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               _NumberOfBands  =   1
               _Band(0).Cols   =   2
            End
         End
      End
      Begin SimpleCombo.Combo comUnidade 
         Height          =   315
         Left            =   7680
         TabIndex        =   12
         ToolTipText     =   "Informe a unidade de medida."
         Top             =   1440
         Width           =   2295
         _ExtentX        =   4048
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
      Begin SimpleCombo.Combo comboTipoDeProduto 
         Height          =   315
         Left            =   2040
         TabIndex        =   13
         ToolTipText     =   "Informe o tipo de Equipamento."
         Top             =   1440
         Width           =   2295
         _ExtentX        =   4048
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
      Begin SimpleCombo.Combo ComboLinhaDoProduto 
         Height          =   315
         Left            =   7680
         TabIndex        =   14
         ToolTipText     =   "Informe a Linha do Equipamento."
         Top             =   1080
         Width           =   2295
         _ExtentX        =   4048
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
      Begin SimpleCombo.Combo ComboMarca 
         Height          =   315
         Left            =   2040
         TabIndex        =   15
         ToolTipText     =   "Informe a Marca do Equipamento."
         Top             =   1080
         Width           =   2295
         _ExtentX        =   4048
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
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   3
         Left            =   735
         TabIndex        =   52
         Top             =   2880
         Width           =   1260
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Index           =   13
         Left            =   2790
         TabIndex        =   31
         Top             =   2160
         Width           =   180
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Aliquota IBPT:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   12
         Left            =   585
         TabIndex        =   30
         Top             =   2160
         Width           =   1410
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Reposição:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   0
         Left            =   360
         TabIndex        =   28
         Top             =   2520
         Width           =   1650
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "NCM:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   10
         Left            =   7110
         TabIndex        =   25
         Top             =   1800
         Width           =   525
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Linha do Produto:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   9
         Left            =   5880
         TabIndex        =   24
         Top             =   1080
         Width           =   1755
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   8
         Left            =   945
         TabIndex        =   23
         Top             =   720
         Width           =   1050
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Produto:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   7
         Left            =   330
         TabIndex        =   22
         Top             =   1440
         Width           =   1665
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código de Barra:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   25
         Left            =   5985
         TabIndex        =   21
         Top             =   360
         Visible         =   0   'False
         Width           =   1650
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Peso:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   6
         Left            =   7080
         TabIndex        =   20
         Top             =   2160
         Width           =   555
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   4
         Left            =   6765
         TabIndex        =   19
         Top             =   1440
         Width           =   870
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Classificação Fiscal:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   1
         Left            =   0
         TabIndex        =   18
         Top             =   1800
         Width           =   1995
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   2
         Left            =   1170
         TabIndex        =   17
         Top             =   360
         Width           =   825
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   5
         Left            =   1305
         TabIndex        =   16
         Top             =   1080
         Width           =   690
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   12930
      _ExtentX        =   22807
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
      Picture         =   "Vendas_CadastroAcessorios.frx":1F9F
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10920
      TabIndex        =   50
      Top             =   7800
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      Caption         =   "Reg.:"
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
      Picture         =   "Vendas_CadastroAcessorios.frx":1FBB
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   240
      Picture         =   "Vendas_CadastroAcessorios.frx":21A4
      Top             =   7800
      Width           =   5700
   End
End
Attribute VB_Name = "VendasAcessoriosProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstProdutos As New ADODB.Recordset
Dim rstUnidade As New ADODB.Recordset
Dim SqlViewProdutos As String
Dim sqlViewUnidade As String
Dim SqlViewSubGrupo As String
Dim lSave As Boolean
Private myWhoTable As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property


Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "ACES_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "ACES_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "ACES_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "ACES_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "ACES_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "ACES_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "ACES_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "ACES_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "ACES_NEW")

End Function

Private Sub SaldoEstoque()
        On Error Resume Next
        txtDisponivel.Text = txtEstoque.Text - txtEmObras.Text
End Sub

Private Sub SEstoque(argID As Long)
        If txtIDComponente.Text = "" Then Exit Sub

        Dim rstEstoque As New ADODB.Recordset
        Dim cmdEstoque As New ADODB.Command
        
        Set cmdEstoque.ActiveConnection = CnnConexao
            cmdEstoque.CommandText = "SPReturn_AcessoriosEmObras"
        Set rstEstoque = cmdEstoque.Execute(, txtIDComponente.Text, adCmdStoredProc)
        With rstEstoque
              If Not .EOF Then
                      If Not IsNull(!EmObras) Then txtEmObras.Text = !EmObras
              End If
               .Close
               Set rstEstoque = Nothing
               Set cmdEstoque = Nothing
         End With
         
         txtDisponivel.Text = CDbl(txtEstoque.Text) - CDbl(txtEmObras.Text)
         CnnConexao.Execute "Update Vendas_CadastroComponentes set EmObras = " & txtEmObras.Text & " Where ID_Componente = " & txtIDComponente.Text
         
End Sub
 Private Sub STitleValores()
          With MSHFlexGridValores
                .Clear: .Rows = 2: .Cols = 4: .Row = 0
                .Col = 0: .Text = vbNullString: .ColWidth(0) = 0
                .Col = 1: .ColWidth(1) = 1000: .Text = "Nr. Dias": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&: .ColAlignment(1) = flexAlignCenterCenter
                .Col = 2: .ColWidth(2) = 2000: .Text = "Valor R$": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 3: .ColWidth(3) = 2000: .Text = "Valor Adicional": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .BackColorFixed = &HC00000
                .Row = 1: .Col = 1
        End With
End Sub

Private Sub SAtualizaVisaoEstoque(argCodigo As String)
        If Trim(argCodigo) = vbNullString Then Exit Sub
        
        S_Message "Carregando Consulta..."
        Dim cmdEstoque As New ADODB.Command
        Dim rstEstoque As New ADODB.Recordset

        Set cmdEstoque.ActiveConnection = CnnConexao
            cmdEstoque.CommandText = "SPEstoque_ReturnControleEstoque"
        Set rstEstoque = cmdEstoque.Execute(, Array(argCodigo, EmpresaID), adCmdStoredProc)
                     
        rstEstoque.Close
        S_EndOFMessage
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o código do Produto.", "Busca pelo Código do Produto.")
          If Trim(Busca) <> vbNullString Then
              With rstProdutos
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "Codigo='" & Busca & "'"
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Produto foi encontrado com o código pedido.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é código do Produto.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub

Private Sub SCombos()
          S_Message "Carregando combo de Unidade..."
                    With rstUnidade
                           If .RecordCount > 0 Then
                              .MoveLast: .MoveFirst
                              comUnidade.DataArray = .GetRows(.RecordCount)
                           End If
                           .Close
                           Set rstUnidade = Nothing
                    End With

        S_Message "Carregando combo de Tipo de Produto..."
                  Dim rstCombo As New ADODB.Recordset
                  Let SqlView = "SystemTabelaCbo_TipoDeProduto"
                  Set rstCombo = CreateObject("ADODB.RecordSet")
                  Set rstCombo.ActiveConnection = CnnConexao
                      rstCombo.Open SqlView, , adOpenKeyset, adCmdTable

                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboTipoDeProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                  End With


        S_Message "Carregando combo de Linha de produto..."
                  Let SqlView = "SPVendas_CboTabelaLinhaDoProduto"
                  Set rstCombo = CreateObject("ADODB.RecordSet")
                  Set rstCombo.ActiveConnection = CnnConexao
                      rstCombo.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboLinhaDoProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                  End With
 
          S_Message "Carregando combo de Linha de produto..."
                  Let SqlView = "Pesquisa_Marcas"
                  Set rstCombo = CreateObject("ADODB.RecordSet")
                  Set rstCombo.ActiveConnection = CnnConexao
                      rstCombo.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboMarca.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                  End With
        
         S_EndOFMessage
End Sub

Private Sub SToReport()
         S_Reports "rptVendasAcessorios_Sintetico.rpt", "Vendas_CadastroComponentes", cOpcaoDireta, IIf(Trim(txtIDComponente.Text) = vbNullString, 0, txtIDComponente.Text)
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstProdutos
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

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SMarcarCelulaAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
        For Forloop = 0 To Grade.Cols - 1
            Grade.Col = Forloop
            Grade.CellBackColor = CorAUsar
        Next
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer
        Dim CountLine As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            'SendKeys "{DOWN}", True
        Next
        aGrade.Col = 1
End Sub

Private Sub ComboLinhaDoProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comboTipoDeProduto.SetFocus
End Sub

Private Sub ComboMarca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboLinhaDoProduto.SetFocus
End Sub

Private Sub comboTipoDeProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comUnidade.SetFocus
End Sub


Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub


Private Sub comUnidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtClassificacaoFiscal.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: If F_Password(IDUsuario, "ACES_REPORT") Then SToReport
               Case vbKeyF5: If F_Password(IDUsuario, "ACES_SEARCH") Then SToSearch
               Case vbKeyF6: If F_Password(IDUsuario, "ACES_EXCLUDE") Then SToExclude
               Case vbKeyF7: If F_Password(IDUsuario, "ACES_SAVE") Then SToSave
               Case vbKeyF8: If F_Password(IDUsuario, "ACES_NEW") Then SToNew
               Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "ACES_MOVEFIRST") Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "ACES_MOVEFIRST") Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "ACES_MOVEFIRST") Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "ACES_MOVEFIRST") Then SToLastRegister
               Case vbKeyEscape: SToExit

        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Acessorios", "Acessorio", False, True
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroComponentes") Then GoTo GoForm_Load
                         
                  Let SqlViewProdutos = "Select * From Vendas_CadastroComponentes " & _
                                        "Where FlagExclusao=False Order By DescricaoResumida"
                  If IniToShowComboCode Then
                     Let SqlViewSubGrupo = "SPVendas_ReturnCadastroSubGrupoCode"
                     Let sqlViewUnidade = "SPVendas_CboTabelaUnidadeDeMedidas_Code"
                  Else
                     Let SqlViewSubGrupo = "SPVendas_ReturnCadastroSubGrupo"
                     Let sqlViewUnidade = "SPVendas_CboTabelaUnidadeDeMedidas"
                  End If
                                          
        S_Message "Abrindo tabela Produtos..."
                   Set rstProdutos = CreateObject("ADODB.RecordSet")
                   Set rstProdutos.ActiveConnection = CnnConexao
                       rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
                   
        S_Message "Abrindo tabela de Unidade.."
                   Set rstUnidade = CreateObject("ADODB.RecordSet")
                   Set rstUnidade.ActiveConnection = CnnConexao
                       rstUnidade.Open sqlViewUnidade, , adOpenKeyset, adCmdTable
                   
                   STitleValores
                   S_ShotCutKeyBaseboard rstProdutos.AbsolutePosition, rstProdutos.RecordCount, Me
                   SCombos

        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  txtEstoque.Text = 0
                  txtEmObras.Text = 0
                  S_Senha
        
        txtCodigo.SetFocus
errGoForm_Load:
        S_EndOFMessage
         Exit Sub
GoForm_Load:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstProdutos.Close
        Set rstProdutos = Nothing
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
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

Private Sub MSHFlexGridValores_Click()
       S_ToMarkActiveCell MSHFlexGridValores.Col, MSHFlexGridValores.Row, MSHFlexGridValores
End Sub

Private Sub MSHFlexGridValores_KeyPress(KeyAscii As Integer)
            On Error GoTo errMSHFlexGridValores
            
            With MSHFlexGridValores
                 Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                    Case vbKeyReturn
                         Select Case .Col
                                Case 1 'Dias de locação
                                     If Trim(.Text) = vbNullString Then
                                        If MsgBox("Deseja gravar os Valores?", vbInformation + vbYesNo + vbDefaultButton2, "Pedido de gravação") = vbYes Then
                                           SToSave
                                        Else
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                        End If
                                     Else
                                        .Text = F_Zero(.Text, 2)
                                        .Col = 2
                                        .SetFocus
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                     End If
                                Case 2 'Valor
                                     If .Text = vbNullString Then
                                        S_ErroBox "Valor de Locação não pode ficar em branco.", _
                                                  "Preencha o Valor de Locação.", _
                                                  "Validação da linha da grade"
                                         
                                     End If
                                     .Text = Format(.Text, cMaskCurrency)
                                     .Col = 3
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                Case 3 'Valor adicional
                                     If .Text = vbNullString Then
                                        .Text = "0,00"
                                     End If
                                     If .TextMatrix(.Rows - 1, 1) <> vbNullString Then .AddItem vbNullString
                                     
                                     S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridValores
 
                                     .SetFocus
                                     .Row = .Rows - 1
                                     .Col = 1
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                     .SetFocus
 
                                     SLastLine MSHFlexGridValores
                              End Select
                         Case vbKeyBack
                              If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                    .Text = Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                          Case Else
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                   End Select
            End With

            Exit Sub

GoMSHFDetalhes:
               MSHFlexGridValores.Col = 1: MSHFlexGridValores.Row = 1
               S_ToMarkActiveCell MSHFlexGridValores.Col, MSHFlexGridValores.Row, MSHFlexGridValores
               MSHFlexGridValores.SetFocus
               S_EndOFMessage
               Exit Sub

errMSHFlexGridValores:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
End Sub

Private Sub MSHFlexGridValores_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyDelete Then
                If MsgBox("Deseja Excluir este Valor de Locação?", _
                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                             "Pedido de Exclusão de Preços") = vbYes Then
                   MSHFlexGridValores.RemoveItem MSHFlexGridValores.Row
                End If
         End If
End Sub

Private Sub MSHFlexGridValores_SelChange()
           S_ToMarkRowsActive MSHFlexGridValores.Row, MSHFlexGridValores
           MSHFlexGridValores.Col = 1
End Sub

Private Sub txtAliquotaIBPT_GotFocus()
        With txtAliquotaIBPT
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAliquotaIBPT_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               If txtAliquotaIBPT.Text = vbNullString Then txtAliquotaIBPT.Text = 0
               txtAliquotaIBPT.Text = Format(txtAliquotaIBPT.Text, cMaskCurrency)
               txtPeso.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtAliquotaIBPT_LostFocus()
        txtAliquotaIBPT.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Produto..."
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstProdutos
                If .RecordCount > 0 Then .MoveFirst
                .Find "ID_Componente =" & txtAutomatico.Text
                If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub


Private Sub TxtClassificacaoFiscal_GotFocus()
          With txtClassificacaoFiscal
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtClassificacaoFiscal_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtNCM.SetFocus
End Sub

Private Sub TxtClassificacaoFiscal_LostFocus()
        txtClassificacaoFiscal.BackColor = IniColorLostFocus
End Sub

Private Sub TxtCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me
        S_LockButton Me, True
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
           If FProdutos("Codigo") Then
              With rstProdutos
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "Codigo='" & txtCodigo.Text & "'"
                   If Not .EOF Then SToLoad
               End With
               txtDescricaoResumida.SetFocus
           End If
       End If
End Sub

Private Function FProdutos(aField As String) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        Select Case aField
                 Case "Codigo"
                        If Trim(txtCodigo.Text) = vbNullString Then
                           S_ErroBox "Código não pode ficar em branco...", _
                                         "Verifique a digitação...", _
                                         "Validação de Campos."
                           Flag = False
                        End If
               Case "Descricao"
                    If Trim(txtDescricaoResumida.Text) = vbNullString Then
                        S_ErroBox "Descrição em Branco...", _
                                  "O campo Descrição não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
              Case "Unidade"
                    If comUnidade.id = 0 Then
                       S_ErroBox "Unidade de Medida não informada...", _
                                 "Informe uma Unidade de Medida cadastrada...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "NCM"
                    If Trim(txtNCM.Text) <> vbNullString Then
                            Dim rstNCM As New ADODB.Recordset
                            Dim cmdNCM As New ADODB.Command
                            
                            Set cmdNCM.ActiveConnection = CnnConexao
                                cmdNCM.CommandText = "SP_ReturnNCM"
                            Set rstNCM = cmdNCM.Execute(, txtNCM.Text, adCmdStoredProc)
                            With rstNCM
                                 If .RecordCount = 0 Then
                                        S_ErroBox "NCM não encontrado...", _
                                                  "Informe um NCM valido...", _
                                                  "Validação de Campos."
                                        Flag = False
                                 End If
                            End With
                     Else
                            Flag = True
                     End If
        End Select

        If Not Flag Then
           Select Case aField
                    Case "Codigo": txtCodigo.SetFocus
                    Case "Descricao": txtDescricaoResumida.SetFocus
                    Case "Unidade": comUnidade.SetFocus
                    Case "NCM": txtNCM.SetFocus
            End Select
        End If

        FProdutos = Flag
End Function

Private Sub txtCodigo_GotFocus()
          txtCodigo.SelLength = txtCodigo.MaxLength
          txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_LostFocus()
          txtCodigo.BackColor = IniColorLostFocus
          If Trim(txtCodigo.Text) <> vbNullString Then
              SAtualizaVisaoEstoque txtCodigo.Text
          End If
End Sub

Private Sub txtCodigoBarra_Change()
        lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtCodigoBarra_GotFocus()
          txtCodigoBarra.SelLength = txtCodigoBarra.MaxLength
          txtCodigoBarra.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigoBarra_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If FProdutos("CodigoBarra") Then txtDescricaoResumida.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                  KeyAscii = 0
          End If
End Sub

Private Sub txtCodigoBarra_LostFocus()
          txtCodigoBarra.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoResumida_Change()
        Me.Caption = VersaoWin & " " & txtCodigo.Text & "-" & txtDescricaoResumida.Text
        lSave = True: S_Buttom "IO", lSave, Me
         S_LockButton Me, True
End Sub

Private Sub txtDescricaoResumida_GotFocus()
        With txtDescricaoResumida
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoResumida_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then ComboMarca.SetFocus
End Sub

Private Sub txtDescricaoResumida_LostFocus()
        txtDescricaoResumida.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstoque_GotFocus()
        With txtEstoque
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstoque_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtEstoque.Text = vbNullString Then txtEstoque.Text = 0
           SaldoEstoque
           SToSave
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                 KeyAscii = 0
       End If
End Sub

Private Sub txtEstoque_LostFocus()
        txtEstoque.BackColor = IniColorGoFocus
End Sub


Private Sub TxtNCM_GotFocus()
        With txtNCM
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtNCM_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAliquotaIBPT.SetFocus
End Sub

Private Sub TxtNCM_LostFocus()
        txtNCM.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               SToSave
               With MSHFlexGridValores
                    .Row = 1
                    .Col = 1
                    .SetFocus
              End With
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtPeso_GotFocus()
        txtPeso.SelLength = txtPeso.MaxLength
        txtPeso.BackColor = IniColorGoFocus
End Sub

Private Sub txtPeso_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorVenda.SetFocus
End Sub

Private Sub txtPeso_LostFocus()
        txtPeso.BackColor = IniColorLostFocus
        txtPeso.Text = Format(txtPeso.Text, cMaskCurrency)
End Sub

Private Sub SToLoad()
        
        On Error GoTo errGoSToLoad

        SToNew

        If rstProdutos.BOF Then Exit Sub
        If rstProdutos.EOF Then Exit Sub

        S_Message "Carregando do informação do banco de dados..."
        
        With rstProdutos
                txtIDComponente.Text = !ID_Componente
                If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                If Not IsNull(!CodigoBarra) Then txtCodigoBarra.Text = !CodigoBarra
                If Not IsNull(!DescricaoResumida) Then txtDescricaoResumida.Text = !DescricaoResumida
                If Not IsNull(!ID_Marca) Then ComboMarca.id = !ID_Marca
                If Not IsNull(!ID_Unidade) Then comUnidade.id = !ID_Unidade
                If Not IsNull(!ID_TipoDeProduto) Then comboTipoDeProduto.id = !ID_TipoDeProduto
                If Not IsNull(!ID_LinhaDoProduto) Then ComboLinhaDoProduto.id = !ID_LinhaDoProduto
                If Not IsNull(!Peso) Then txtPeso.Text = Format(CDbl(!Peso), cMaskCurrency)
                If Not IsNull(!NCM) Then txtNCM.Text = !NCM
                If Not IsNull(!AliquotaIBPT) Then txtAliquotaIBPT.Text = Format(!AliquotaIBPT, cMaskCurrency)
                If Not IsNull(!ClassificacaoFiscal) Then txtClassificacaoFiscal.Text = !ClassificacaoFiscal
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                If Not IsNull(!ValorVenda) Then txtValorVenda.Text = Format(CDbl(!ValorVenda), cMaskCurrency)
                If Not IsNull(!Estoque) Then txtEstoque.Text = Format(CDbl(!Estoque), cMaskCurrency)
                
                SFaixaValores txtIDComponente.Text
                SEstoque txtIDComponente.Text
                
                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        S_Senha

GoSToLoad:
     
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SFaixaValores(argID As Long)
        Dim rstFaixaValores As New ADODB.Recordset
        Dim cmdFaixaValores As New ADODB.Command
        
        Set cmdFaixaValores.ActiveConnection = CnnConexao
            cmdFaixaValores.CommandText = "SPReturn_FaixaValoresAcessorios"
        Set rstFaixaValores = cmdFaixaValores.Execute(, txtIDComponente.Text, adCmdStoredProc)
        With rstFaixaValores
              STitleValores
              
              Do While Not .EOF
                       MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 0) = !ID_Componente
                       MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 1) = IIf(IsNull(!Faixa), vbNullString, !Faixa)
                       MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 2) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                       MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 3) = IIf(IsNull(!ValorAdicional), vbNullString, Format(!ValorAdicional, cMaskCurrency))
                       MSHFlexGridValores.AddItem vbNullString
                       .MoveNext
               Loop
               .Close
               Set rstFaixaValores = Nothing
               Set cmdFaixaValores = Nothing
         End With

End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        Dim Controles As Control
        S_Message "Limpando campos para novas entradas..."
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        txtEmObras.Text = 0
        txtEstoque.Text = 0
        txtAliquotaIBPT.Text = 0
        ComboMarca.id = 0
        
        S_ShotCutKeyBaseboard rstProdutos.AbsolutePosition, rstProdutos.RecordCount, Me
        txtCodigo.SetFocus

errGoSToNew:
        S_EndOFMessage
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

Private Sub SToLastRegister()
        If F_NavigateRegister(rstProdutos, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstProdutos, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstProdutos, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstProdutos, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoParameters = "Vendas_CadastroComponentes|ID_Componente/Codigo/DescricaoResumida|ID_Componente/Código/Descrição|1|2"
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "txtAutomatico"
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo GoSToExclude
        If Trim(txtIDComponente.Text) = vbNullString Then
           S_ErroBox "Sem Acessório ativo...", _
                     "Para poder excluir é necessário que o Acessório esteja ativo em tela.", _
                     "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir este Acessório?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_CadastroComponentes", txtIDComponente.Text, "Componente") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  rstProdutos.Close
                  S_Message "Abrindo tabela Produtos..."
                  Set rstProdutos = CreateObject("ADODB.RecordSet")
                  Set rstProdutos.ActiveConnection = CnnConexao
                      rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave()
     
        On Error GoTo GoSToSave

        S_Message "Consistindo dos dados para gravação..."
                    If Not FProdutos("Codigo") Then GoTo GoSToSave
                    If Not FProdutos("Descricao") Then GoTo GoSToSave
                    If Not FProdutos("Unidade") Then GoTo GoSToSave

                    S_Message "Gravando..."
                            With rstProdutos
                                   If Trim(txtIDComponente.Text) = vbNullString Then
                                      .AddNew
                                   Else
                                       If .RecordCount > 0 Then .MoveFirst
                                       .Find "ID_Componente =" & txtIDComponente.Text
                                       If Not .EOF Then
                                          If MsgBox("Acessório já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                       Else
                                           .AddNew
                                       End If
                                    End If
                                   !ID_Empresa = EmpresaID
                                   !Codigo = txtCodigo.Text
                                   !CodigoBarra = IIf(Trim(txtCodigoBarra.Text) = vbNullString, Null, txtCodigoBarra.Text)
                                   !DescricaoResumida = IIf(Trim(txtDescricaoResumida.Text) = vbNullString, Null, txtDescricaoResumida.Text)
                                   !ID_Marca = IIf(ComboMarca.id = 0, 0, ComboMarca.id)
                                   !ID_Unidade = IIf(comUnidade.id = 0, 0, comUnidade.id)
                                   !ID_TipoDeProduto = IIf(comboTipoDeProduto.id = 0, 0, comboTipoDeProduto.id)
                                   !ID_LinhaDoProduto = IIf(ComboLinhaDoProduto.id = 0, 0, ComboLinhaDoProduto.id)
                                   !Peso = CDbl(IIf(Trim(txtPeso.Text) = vbNullString, "0", txtPeso.Text))
                                   !ClassificacaoFiscal = IIf(Trim(txtClassificacaoFiscal.Text) = vbNullString, Null, txtClassificacaoFiscal.Text)
                                   !NCM = IIf(Trim(txtNCM.Text) = vbNullString, Null, txtNCM.Text)
                                   !AliquotaIBPT = CDbl(IIf(Trim(txtAliquotaIBPT.Text) = vbNullString, 0, txtAliquotaIBPT.Text))
                                   !ValorVenda = CDbl(IIf(Trim(txtValorVenda.Text) = vbNullString, "0", txtValorVenda.Text))
                                   !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                                   !Estoque = CDbl(IIf(Trim(txtEstoque.Text) = vbNullString, "0", txtEstoque.Text))
                                   !EmObras = CDbl(IIf(Trim(txtEmObras.Text) = vbNullString, "0", txtEmObras.Text))
                                   If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                                   .Update
                                   Rem ***
                                   txtIDComponente.Text = !ID_Componente
                                   
                                   'Salva Valores de Locação
                                   CnnConexao.Execute "Delete * From Vendas_CadastroComponentesFaixas " & _
                                                      "Where ID_Componente = " & txtIDComponente.Text
                                   Dim CountGrid As Integer
                                   
                                   For CountGrid = 1 To MSHFlexGridValores.Rows - 1
                                         If MSHFlexGridValores.TextMatrix(CountGrid, 1) <> vbNullString Then
                                                         CnnConexao.Execute ("Insert Into Vendas_CadastroComponentesFaixas (ID_Empresa, ID_Componente, Faixa, Valor, ValorAdicional, DataCadastro) " & _
                                                                            "Values (" & EmpresaID & ", " & txtIDComponente.Text & ", " & MSHFlexGridValores.TextMatrix(CountGrid, 1) & ", " & Replace(Replace(MSHFlexGridValores.TextMatrix(CountGrid, 2), ".", ""), ",", ".") & ", " & Replace(Replace(MSHFlexGridValores.TextMatrix(CountGrid, 3), ".", ""), ",", ".") & ",'" & Date & "')")
                                         End If
                                    
                                   Next
                                   MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                                   SPosicionamento
                         End With

GoSToSave:
        S_EndOFMessage
End Sub

Private Sub TxtValorVenda_GotFocus()
        txtValorVenda.SelLength = txtPeso.MaxLength
        txtValorVenda.BackColor = IniColorGoFocus
End Sub

Private Sub TxtValorVenda_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               
               txtObservacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub TxtValorVenda_LostFocus()
        txtValorVenda.BackColor = IniColorLostFocus
        If txtValorVenda.Text = "" Then txtValorVenda.Text = 0
        txtValorVenda.Text = Format(txtValorVenda.Text, cMaskCurrency)
End Sub
