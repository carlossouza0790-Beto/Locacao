VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasObra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Obras"
   ClientHeight    =   8865
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14430
   Icon            =   "Vendas_Obra.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8865
   ScaleWidth      =   14430
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   12840
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   62
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   63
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
         Picture         =   "Vendas_Obra.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   64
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
         Picture         =   "Vendas_Obra.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   65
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
         Picture         =   "Vendas_Obra.frx":107B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   66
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
         Picture         =   "Vendas_Obra.frx":1278
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   67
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
         Picture         =   "Vendas_Obra.frx":1481
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   68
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
         Picture         =   "Vendas_Obra.frx":1668
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   69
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
         Picture         =   "Vendas_Obra.frx":17F3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   70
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
         Picture         =   "Vendas_Obra.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   71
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
         Picture         =   "Vendas_Obra.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   72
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
         Picture         =   "Vendas_Obra.frx":1D73
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   240
      ScaleHeight     =   315
      ScaleWidth      =   195
      TabIndex        =   19
      Top             =   4080
      Visible         =   0   'False
      Width           =   255
   End
   Begin TabDlg.SSTab SSTabObras 
      Height          =   8295
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   14631
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BackColor       =   12632256
      ForeColor       =   8421504
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Obras"
      TabPicture(0)   =   "Vendas_Obra.frx":1F67
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCliente(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Cobrança"
      TabPicture(1)   =   "Vendas_Obra.frx":1F83
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameCliente(1)"
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameCliente 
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
         Height          =   7695
         Index           =   0
         Left            =   120
         TabIndex        =   32
         Top             =   75
         Width           =   12495
         Begin VB.CommandButton butCep 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3000
            Picture         =   "Vendas_Obra.frx":1F9F
            Style           =   1  'Graphical
            TabIndex        =   73
            Top             =   1560
            Width           =   375
         End
         Begin VB.TextBox txtTelefone 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   55
            Top             =   3000
            Width           =   4335
         End
         Begin VB.TextBox txtCelular 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8160
            MaxLength       =   50
            TabIndex        =   54
            Top             =   3000
            Width           =   4095
         End
         Begin VB.TextBox txtEmail 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   53
            Top             =   3360
            Width           =   4335
         End
         Begin VB.TextBox txtContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8160
            MaxLength       =   80
            TabIndex        =   52
            Top             =   3360
            Width           =   4095
         End
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   100
            TabIndex        =   4
            ToolTipText     =   "Informe o Endereço da obra."
            Top             =   1920
            Width           =   7935
         End
         Begin VB.TextBox txtNome 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   100
            TabIndex        =   1
            ToolTipText     =   "Informe o nome da Obra"
            Top             =   840
            Width           =   7935
         End
         Begin VB.TextBox txtCEI 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10320
            MaxLength       =   20
            TabIndex        =   0
            ToolTipText     =   "Informe o código do CEI."
            Top             =   1200
            Width           =   2055
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10680
            MaxLength       =   10
            TabIndex        =   5
            ToolTipText     =   "Informe o número do endereço da obra."
            Top             =   1920
            Width           =   975
         End
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   6
            ToolTipText     =   "Informe o complemento da obra (ex. referência, segundo número, lote, quadra)."
            Top             =   2280
            Width           =   7935
         End
         Begin VB.TextBox txtObservacao 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   255
            ScrollBars      =   2  'Vertical
            TabIndex        =   10
            ToolTipText     =   "Informe uma observação ou caracteristicas da obra (Tamanho 225 posições)"
            Top             =   3720
            Width           =   10455
         End
         Begin VB.TextBox vrtIDObras 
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
            TabIndex        =   35
            Top             =   240
            Visible         =   0   'False
            Width           =   720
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
            TabIndex        =   34
            Top             =   1440
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtBairro 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   7
            ToolTipText     =   "Informe o Bairro da obra."
            Top             =   2640
            Width           =   3495
         End
         Begin VB.TextBox txtCidade 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6240
            MaxLength       =   50
            TabIndex        =   8
            ToolTipText     =   "Informe a Cidade da Obra"
            Top             =   2640
            Width           =   3495
         End
         Begin VB.TextBox txtEstado 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10680
            MaxLength       =   2
            TabIndex        =   9
            ToolTipText     =   "Informe o Estado da Obra"
            Top             =   2640
            Width           =   615
         End
         Begin VB.TextBox txtFantasia 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   2
            ToolTipText     =   "Informe uma nome fantasia para a obra."
            Top             =   1200
            Width           =   7935
         End
         Begin VB.TextBox vrtSituacao 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6960
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   33
            ToolTipText     =   "Situação da Obra."
            Top             =   0
            Visible         =   0   'False
            Width           =   2535
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1800
            TabIndex        =   3
            ToolTipText     =   "Informe o número do CEP"
            Top             =   1560
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   9
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "#####-###"
            PromptChar      =   "_"
         End
         Begin SimpleCombo.Combo ComboSituacao 
            Height          =   315
            Left            =   6960
            TabIndex        =   48
            Top             =   0
            Visible         =   0   'False
            Width           =   2535
            _ExtentX        =   4471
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
         Begin SimpleCombo.Combo comboCliente 
            Height          =   315
            Left            =   1800
            TabIndex        =   50
            ToolTipText     =   "Informe o cliente "
            Top             =   360
            Width           =   7845
            _ExtentX        =   13838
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
            Height          =   3135
            Left            =   120
            TabIndex        =   60
            ToolTipText     =   "Clique duas vezes para carregar os dados da obra."
            Top             =   4440
            Width           =   12225
            _ExtentX        =   21564
            _ExtentY        =   5530
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   4210752
            BackColorSel    =   16777215
            FocusRect       =   2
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Obras"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   435
            Index           =   0
            Left            =   240
            TabIndex        =   61
            Top             =   4080
            Width           =   11400
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Telefone:"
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
            Left            =   735
            TabIndex        =   59
            Top             =   3000
            Width           =   945
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Celular:"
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
            Left            =   7320
            TabIndex        =   58
            Top             =   3000
            Width           =   750
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "E-Mail:"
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
            Left            =   990
            TabIndex        =   57
            Top             =   3360
            Width           =   690
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contato:"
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
            Left            =   7200
            TabIndex        =   56
            Top             =   3360
            Width           =   885
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   14
            Left            =   840
            TabIndex        =   51
            Top             =   360
            Width           =   840
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Obra:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   2
            Left            =   1080
            TabIndex        =   47
            Top             =   840
            Width           =   600
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Endereço:"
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
            Left            =   675
            TabIndex        =   46
            Top             =   1920
            Width           =   1005
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro:"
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
            Left            =   1035
            TabIndex        =   45
            Top             =   2640
            Width           =   645
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cep:"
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
            Left            =   1215
            TabIndex        =   44
            Top             =   1560
            Width           =   465
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CEI:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   1
            Left            =   9840
            TabIndex        =   43
            Top             =   1200
            Width           =   450
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cidade:"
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
            Left            =   5385
            TabIndex        =   42
            Top             =   2640
            Width           =   750
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Complemento:"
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
            Left            =   270
            TabIndex        =   41
            Top             =   2280
            Width           =   1410
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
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
            Left            =   420
            TabIndex        =   40
            Top             =   3720
            Width           =   1260
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fantasia:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   32
            Left            =   660
            TabIndex        =   39
            Top             =   1200
            Width           =   1020
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Situação:"
            BeginProperty Font 
               Name            =   "Verdana"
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
            Left            =   5520
            TabIndex        =   38
            Top             =   0
            Visible         =   0   'False
            Width           =   960
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nro:"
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
            Left            =   9915
            TabIndex        =   37
            Top             =   1920
            Width           =   420
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Estado:"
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
            Left            =   9840
            TabIndex        =   36
            Top             =   2640
            Width           =   765
         End
      End
      Begin VB.Frame FrameCliente 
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
         Height          =   7695
         Index           =   1
         Left            =   -74880
         TabIndex        =   21
         Top             =   45
         Width           =   12495
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   9
            Left            =   2535
            Picture         =   "Vendas_Obra.frx":3C99
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Pesquisa no Cadastro de Estado."
            Top             =   2280
            Width           =   375
         End
         Begin VB.TextBox txtEstadoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2055
            MaxLength       =   2
            TabIndex        =   17
            ToolTipText     =   "Informe o estado de cobrança do endereço."
            Top             =   2280
            Width           =   495
         End
         Begin VB.TextBox txtCidadeCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2055
            MaxLength       =   50
            TabIndex        =   16
            ToolTipText     =   "Informe a cidade de cobrança do endereço."
            Top             =   1920
            Width           =   6720
         End
         Begin VB.TextBox txtBairroCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2055
            MaxLength       =   50
            TabIndex        =   15
            ToolTipText     =   "Informe o bairro de cobrança do endereço."
            Top             =   1560
            Width           =   6735
         End
         Begin VB.TextBox txtObservacaoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   2820
            Left            =   2055
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   18
            ToolTipText     =   "Informe uma observação sobre o enderecoço de cobrança"
            Top             =   2655
            Width           =   9015
         End
         Begin VB.TextBox txtComplementoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2055
            MaxLength       =   50
            TabIndex        =   14
            ToolTipText     =   "Informe o complemente do endereço de cobrança da obra (ex. referências, segundo número, lotes, quadras)"
            Top             =   1200
            Width           =   6735
         End
         Begin VB.TextBox txtNumeroCobranca 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9600
            MaxLength       =   10
            TabIndex        =   13
            ToolTipText     =   "Informe o número do endereco de cobrança da obra."
            Top             =   840
            Width           =   1215
         End
         Begin VB.TextBox txtEnderecoCobranca 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2055
            MaxLength       =   100
            TabIndex        =   12
            ToolTipText     =   "Informe o endereço de Cobrança da obra."
            Top             =   840
            Width           =   6735
         End
         Begin VB.CheckBox cheEndereco 
            Caption         =   "&Mesmo Endereço..."
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   300
            Left            =   7680
            TabIndex        =   22
            ToolTipText     =   "Eendereço de cobrança igual o endereço da Obra, basta escolher aqui para repetir todo o endereço..."
            Top             =   240
            Width           =   2415
         End
         Begin MSMask.MaskEdBox masCepCobranca 
            Height          =   300
            Left            =   2055
            TabIndex        =   11
            ToolTipText     =   "Informe o cep do endereço de Cobrança."
            Top             =   480
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   9
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "#####-###"
            PromptChar      =   "_"
         End
         Begin VB.Label LabelCepCobranca 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "<- Existem cep... clique aqui para escolher..."
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   3360
            TabIndex        =   49
            Top             =   480
            Visible         =   0   'False
            Width           =   4890
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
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
            Left            =   630
            TabIndex        =   31
            ToolTipText     =   "Observações gerais..."
            Top             =   2640
            Width           =   1260
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Complemento:"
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
            Left            =   480
            TabIndex        =   30
            ToolTipText     =   "Complemento do endereço de cobranca. (ex: apto, bloco etc...)"
            Top             =   1200
            Width           =   1410
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nro:"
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
            Index           =   11
            Left            =   9120
            TabIndex        =   29
            ToolTipText     =   "Número do endereço de cobrança..."
            Top             =   840
            Width           =   420
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cidade:"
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
            Left            =   1140
            TabIndex        =   28
            ToolTipText     =   "Cidade do endereço de cobrança..."
            Top             =   1920
            Width           =   750
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Estado:"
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
            Index           =   13
            Left            =   1125
            TabIndex        =   27
            ToolTipText     =   "Estado do endereço de cobrança..."
            Top             =   2280
            Width           =   765
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cep:"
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
            Left            =   1425
            TabIndex        =   26
            ToolTipText     =   "Cep do endereço de cobrança..."
            Top             =   480
            Width           =   465
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro:"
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
            Left            =   1245
            TabIndex        =   25
            ToolTipText     =   "Bairro do endereço de cobrança..."
            Top             =   1560
            Width           =   645
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Endereço:"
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
            Index           =   17
            Left            =   885
            TabIndex        =   24
            ToolTipText     =   "Endereço de cobrança..."
            Top             =   840
            Width           =   1005
         End
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   12360
      TabIndex        =   74
      Top             =   8380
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
      Picture         =   "Vendas_Obra.frx":3D48
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Obra.frx":3F31
      Top             =   8400
      Width           =   5700
   End
End
Attribute VB_Name = "VendasObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstObras As New ADODB.Recordset

Private Sub ExportarObra()
   
    Dim Exportar As String
    Dim contentType As String
    Dim url As String
    Dim resposta As String
    
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & vrtIDObras.Text & ";"
    Exportar = Exportar & comboCliente.id & ";"
    Exportar = Exportar & txtCEI.Text & ";"
    Exportar = Exportar & txtNome.Text & ";"
    Exportar = Exportar & txtFantasia.Text & ";"
    Exportar = Exportar & txtEndereco.Text & ";"
    Exportar = Exportar & txtNro.Text & ";"
    Exportar = Exportar & txtComplemento.Text & ";"
    Exportar = Exportar & txtBairro.Text & ";"
    Exportar = Exportar & txtCidade.Text & ";"
    Exportar = Exportar & txtEstado.Text & ";"
    Exportar = Exportar & MasCep.Text & ";"
    Exportar = Exportar & txtTelefone.Text & ";"
    Exportar = Exportar & txtCelular.Text & ";"
    Exportar = Exportar & txtContato.Text & ";"
    Exportar = Exportar & txtEmail.Text
    
    
    url = UrlMobile & "table=tab_obras&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&obra[]="
    url = url & Exportar
   
    contentType = "text/plain;charset=utf-8"
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
   'MsgBox resposta
    
    Select Case Obj.status
        'Se o token não for enviado ou for inválido
        Case 401
            MsgBox ("Token não enviado ou inválido")
        'Se o token informado for inválido 403
        Case 403
            MsgBox ("Token sem permissão")
    End Select
    
    Exit Sub
Erro:
            MsgBox Err.Description

End Sub

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "OBRA_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "OBRA_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "OBRA_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "OBRA_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "OBRA_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "OBRA_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "OBRA_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "OBRA_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "OBRA_NEW")

End Function
Private Sub SCloseAbas(argFlag As Boolean)
        SSTabObras.TabEnabled(1) = argFlag
End Sub

Private Sub SCombos()
       S_Message "Carregando clientes"
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SPVendas_ReturnCadastroCliente"
                  Set rstCombo = cmdCombo.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboCliente.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                       Set cmdCombo = Nothing
                  End With
        S_Message "Carregando Situação..."
                  Let SqlView = "SPVendas_ReturnTabelaSituacaoObras"
                  Set rstCombo = CreateObject("ADODB.RecordSet")
                  Set rstCombo.ActiveConnection = CnnConexao
                      rstCombo.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSituacao.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombo = Nothing
                   End With
                   
        S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstObras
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

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Obras"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Obras"
            .PassVarWhoCheck = "Selecione aqui todos os Obras"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroObras_Code", "SPVendas_ReturnCadastroObras")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Obras"
            .Show
        End With
End Sub

Private Function FObras(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        Select Case aField
               
'               Case "Faturamento"
'                    With txtFaturamento
'                         .Text = IIf(Trim(.Text) = vbNullString, 0, .Text)
'                         If CDbl(.Text) > 31 Then
'                            S_ErroBox "O dia esta fora do padrão de 0 a 31.", _
'                                      "Informe somente número no padrão de 0 a 31..", _
'                                      "Validações de Campos"
'                            Flag = False
'                         End If
'                    End With
               Case "Cep"
                    If Trim(MasCep.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                   "Este campo é comObras somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep And Trim(txtEndereco.Text) = vbNullString Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
                          End If
                       End If
                    End If
               Case "CepCobranca"
                    If Trim(masCepCobranca.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(masCepCobranca.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                   "Este campo é comObras somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep And Trim(txtEnderecoCobranca.Text) = vbNullString Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(masCepCobranca.Text))
                          End If
                       End If
                    End If
               Case "Fantasia"
                    If Trim(txtFantasia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Fantasia não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Nome não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Fantasia"
                    If Trim(txtFantasia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Fantasia não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "CEI"
                    'If Trim(txtCEI.Text) = vbNullString Then
                    '   S_ErroBox "O Campo CEI não pode ficar Vazio.", _
                    '             "Informe o CEI.", _
                    '             "Validação de Campo..."
                    '   Flag = False
                    'End If
                Case "Estado"
                    If Trim(txtEstado.Text) <> vbNullString Then
                       Flag = is_States(txtEstado.Text)
                    End If
                Case "EstadoCobranca"
                    If Trim(txtEstadoCobranca.Text) <> vbNullString Then
                       Flag = is_States(txtEstadoCobranca.Text)
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                 'Case "Faturamento": txtFaturamento.SetFocus
                  Case "CepCobranca": masCepCobranca.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "CEI": txtCEI.SetFocus
                  Case "Estado": txtEstado.SetFocus
                  Case "EstadoCobranca": txtEstadoCobranca.SetFocus
           End Select
        End If
        FObras = Flag
End Function

Private Sub SToLastRegister()
        If F_NavigateRegister(rstObras, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstObras, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstObras, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstObras, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
               .PassVarWhoParameters = "Vendas_CadastroObras|ID_Obras/Fantasia/Nome|ID_Obras/Fantasia/Nome|1|2"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "ID"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
      
        On Error GoTo GoSToExclude

        Dim Flag As Boolean

        If Trim(vrtIDObras.Text) = vbNullString Then
           S_ErroBox "Sem Obra ativa...", _
                     "Para poder excluir é necessário que a Obra esteja ativa em tela.", _
                     "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir esta Obra?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                If F_ExcludeRegister("Vendas_CadastroObras", vrtIDObras.Text, "Obras") Then
                   MsgBox "Exclusão concluída com sucesso...", vbExclamation, "Exclusão de Registro"
                   SToNew
                   rstObras.Requery
                Else
                   MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                End If

GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
    
        On Error GoTo GoSToSave

        Dim AbaAtual As Integer
        Let AbaAtual = SSTabObras.Tab

        S_Message "Consistindo dos dados para gravação..."
                    If Not FObras("Nome", 0) Then GoTo GoSToSave
                    If Not FObras("Fantasia", 0) Then GoTo GoSToSave
                    If Not FObras("Cnpj", 0) Then GoTo GoSToSave
                    If Not FObras("Estado", 0) Then GoTo GoSToSave

                    S_Message "Gravando..."
                            With rstObras
                                 If Trim(vrtIDObras.Text) = vbNullString Or Trim(vrtIDObras.Text) = "0" Then
                                    .AddNew
                                 Else
                                     If .RecordCount > 0 Then .MoveFirst
                                     .Find "ID_Obras=" & vrtIDObras.Text
                                     If Not .EOF Then
                                        If MsgBox("Obra já existe. Deseja altera-la?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                     Else
                                         .AddNew
                                     End If
                                 End If

                                'aba 0
                                !ID_Empresa = EmpresaID
                                !ID_Cliente = comboCliente.id
                                !ID_Situacao = IIf(ComboSituacao.id = 0, 1, ComboSituacao.id)
                                !CEI = IIf(Trim(txtCEI.Text) = vbNullString, Null, txtCEI.Text)
                                !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                                !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                                !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                                !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                                !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                                !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                                !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                                !Cidade = IIf(txtCidade.Text = vbNullString, Null, txtCidade.Text)
                                !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                                !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                                !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                                !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                                !Contato = IIf(Trim(txtContato.Text) = vbNullString, Null, txtContato.Text)
                                !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                                 
                                'aba 1
                                !CepCobranca = IIf(Trim(masCepCobranca.Text) = vbNullString, Null, masCepCobranca.Text)
                                !EnderecoCobranca = IIf(Trim(txtEnderecoCobranca.Text) = vbNullString, Null, txtEnderecoCobranca.Text)
                                !NumeroCobranca = IIf(Trim(txtNumeroCobranca.Text) = vbNullString, Null, txtNumeroCobranca.Text)
                                !ComplementoCobranca = IIf(Trim(txtComplementoCobranca.Text) = vbNullString, Null, txtComplementoCobranca.Text)
                                !BairroCobranca = IIf(txtBairroCobranca.Text = vbNullString, Null, txtBairroCobranca.Text)
                                !CidadeCobranca = IIf(txtCidadeCobranca.Text = vbNullString, Null, txtCidadeCobranca.Text)
                                !EstadoCobranca = IIf(Trim(txtEstadoCobranca.Text) = vbNullString, Null, txtEstadoCobranca.Text)
                               '!DiaFaturamento = IIf(Trim(txtFaturamento.Text) = vbNullString, Null, txtFaturamento.Text)
                                !ObservacaoCobranca = IIf(Trim(txtObservacaoCobranca.Text) = vbNullString, Null, txtObservacaoCobranca.Text)
                                If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                                .Update
                                vrtIDObras.Text = !ID_Obras
                                Rem ***
                          End With
                          SObras
                          If FlagModuloMObile Then ExportarObra
                          
             MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()

        On Error GoTo errGoSToNew
        
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        MasCep.Text = cMaskCepText
        
        ComboSituacao.id = 1
        vrtSituacao.Text = ComboSituacao.Text
        STitle
        Me.Caption = VersaoWin
        S_ShotCutKeyBaseboard rstObras.AbsolutePosition, rstObras.RecordCount, Me
        SSTabObras.Tab = 0
        comboCliente.SetFocus
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo GoSToLoad

        SToNew

        With rstObras
                If .BOF Or .EOF Then
                   S_ErroBox "Não existe Obras cadastradas...", _
                             "Utilize a opção incluir para cadastro Obras.", _
                             "Navegação em Arquivo..."
                   GoTo GoSToLoad
                End If

                S_Message "Carregando do informação do OBRAo de dados..."
                            vrtIDObras.Text = !ID_Obras
                            comboCliente.id = IIf(IsNull(!ID_Cliente), 0, !ID_Cliente)
                            ComboSituacao.id = IIf(IsNull(!ID_Situacao), 0, !ID_Situacao)
                            vrtSituacao.Text = ComboSituacao.Text
                            If Not IsNull(!CEI) Then txtCEI.Text = !CEI
                            If Not IsNull(!Nome) Then txtNome.Text = !Nome
                            If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                            If Not IsNull(!cep) Then MasCep.Mask = vbNullString: MasCep.Text = !cep: MasCep.Mask = cMaskCep
                            If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                            If Not IsNull(!numero) Then txtNro.Text = !numero
                            If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                            If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                            If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                            If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                            If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                            If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                            If Not IsNull(!email) Then txtEmail.Text = !email
                            If Not IsNull(!Contato) Then txtContato.Text = !Contato
                            If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao

                            If Not IsNull(!CepCobranca) Then masCepCobranca.Text = !CepCobranca
                            If Not IsNull(!EnderecoCobranca) Then txtEnderecoCobranca.Text = !EnderecoCobranca
                            If Not IsNull(!NumeroCobranca) Then txtNumeroCobranca.Text = !NumeroCobranca
                            If Not IsNull(!ComplementoCobranca) Then txtComplementoCobranca.Text = !ComplementoCobranca
                            If Not IsNull(!BairroCobranca) Then txtBairroCobranca.Text = !BairroCobranca
                            If Not IsNull(!CidadeCobranca) Then txtCidadeCobranca.Text = !CidadeCobranca
                            If Not IsNull(!EstadoCobranca) Then txtEstadoCobranca.Text = !EstadoCobranca
                            If Not IsNull(!ObservacaoCobranca) Then txtObservacaoCobranca.Text = !ObservacaoCobranca
                    End With
GoSToLoad:
        S_EndOFMessage
End Sub

Private Sub butCep_Click()
On Error Resume Next

        If MasCep.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MasCep.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEndereco.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidade.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstado.Text = CEP_Estado
                     txtEndereco.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MasCep.SetFocus
                End If
        End If
End Sub

Private Sub cheEndereco_Click()
        S_Message "Flag do endereço..."
                If cheEndereco.Value Then
                   masCepCobranca.Text = MasCep.Text
                   txtEnderecoCobranca.Text = txtEndereco.Text
                   txtNumeroCobranca.Text = txtNro.Text
                   txtComplementoCobranca.Text = txtComplemento.Text
                   txtBairroCobranca.Text = txtBairro.Text
                   txtEstadoCobranca.Text = txtEstado.Text
                   txtCidadeCobranca.Text = txtCidade.Text
                   txtObservacaoCobranca.Text = txtObservacao.Text
                   txtObservacaoCobranca.SetFocus
                Else
                   masCepCobranca.Text = cMaskCepText
                   txtEnderecoCobranca.Text = vbNullString
                   txtNumeroCobranca.Text = vbNullString
                   txtComplementoCobranca.Text = vbNullString
                   txtBairroCobranca.Text = vbNullString
                   txtEstadoCobranca.Text = vbNullString
                   txtCidadeCobranca.Text = vbNullString
                   txtObservacaoCobranca.Text = vbNullString
                   masCepCobranca.SetFocus
                End If

        S_EndOFMessage
End Sub




Private Sub ComboCliente_GotFocus()
        If comboCliente.id > 0 Then SObras
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            SObras
            txtNome.SetFocus
         End If
End Sub

Private Sub ComboSituacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCEI.SetFocus
End Sub

Private Sub CommandButtonRodape_Click(Index As Integer)
       With SSTabObras
             Select Case Index
                    Case 0: S_Help Me
                    Case 2
                         If .Tab + 1 < .Tabs Then
                            .Tab = .Tab + 1
                         End If
                  
            End Select
        End With
End Sub


Private Sub STitle()
        With MSHFlexGrid
             .Clear: .Rows = 2: .Cols = 6: .Row = 0
             .Col = 0: .ColWidth(0) = 0: .Text = "IDObra": .ColAlignment(0) = flexAlignLeftCenter
             .Col = 1: .ColWidth(1) = 3780: .Text = "Obra": .ColAlignment(1) = flexAlignLeftCenter
             .Col = 2: .ColWidth(2) = 3600: .Text = "Endereço": .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .ColWidth(3) = 2000: .Text = "Cidade": .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .ColWidth(4) = 1500: .Text = "Telefone": .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .ColWidth(5) = 1500: .Text = "Contato": .ColAlignment(5) = flexAlignLeftCenter
             .Row = 1: .Col = 0
        End With
End Sub
Private Sub SObras()

            Dim rstObrasCliente As New ADODB.Recordset
            Dim cmdObrasCliente As New ADODB.Command
            
            Set cmdObrasCliente.ActiveConnection = CnnConexao
                cmdObrasCliente.CommandText = "SP_ReturnObrasCliente"
            Set rstObrasCliente = cmdObrasCliente.Execute(, comboCliente.id, adCmdStoredProc)
            With rstObrasCliente
                     STitle
                     If .RecordCount > 0 Then
                        .MoveLast: .MoveFirst
                        Do While Not .EOF
                                MSHFlexGrid.Row = MSHFlexGrid.Rows - 1
                                MSHFlexGrid.Col = 0: MSHFlexGrid.Text = !ID_Obras
                                MSHFlexGrid.Col = 1: MSHFlexGrid.Text = IIf(IsNull(!Nome), vbNullString, !Nome)
                                MSHFlexGrid.Col = 2: MSHFlexGrid.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                MSHFlexGrid.Col = 3: MSHFlexGrid.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                                MSHFlexGrid.Col = 4: MSHFlexGrid.Text = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                                MSHFlexGrid.Col = 5: MSHFlexGrid.Text = IIf(IsNull(!Contato), vbNullString, !Contato)
                                MSHFlexGrid.AddItem vbNullString
                                .MoveNext
                        Loop
                     End If
            End With
            rstObrasCliente.Close
            Set rstObrasCliente = Nothing
            Set cmdObrasCliente = Nothing
       
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        With SSTabObras
            Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "OBRA_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "OBRA_SEARCH") Then SToSearch
                   Case vbKeyF6
                        Select Case .Tab
                               Case 0: If F_Password(IDUsuario, "OBRA_EXCLUDE") Then SToExclude
                        End Select
                   Case vbKeyF7
                        Select Case .Tab
                               Case 0: If F_Password(IDUsuario, "OBRA_SAVE") Then SToSave False
                        End Select
                   Case vbKeyF8:  If F_Password(IDUsuario, "OBRA_NEW") Then SToNew
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "OBRA_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "OBRA_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "OBRA_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "OBRA_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
            End Select
        End With
End Sub

Private Sub Form_Load()
       
        On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Obras..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  vrtSituacao.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroObras") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Estado") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Vendas_CadastroObras " & _
                                     "Where (((Vendas_CadastroObras.FlagExclusao)=False) and ((Vendas_CadastroObras.ID_Empresa)=" & EmpresaID & ")) " & _
                                     " Order by ID_Obras"
                                            
        S_Message "Abrindo o arquivo de Obras..."
                  Set rstObras = CreateObject("ADODB.RecordSet")
                  Set rstObras.ActiveConnection = CnnConexao
                      rstObras.Open SqlView, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  SSTabObras.Tab = 0
                  S_ShotCutKeyBaseboard rstObras.AbsolutePosition, rstObras.RecordCount, Me
                  SCloseAbas False

        S_Message "Carregar combos"
                  SCombos

        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  STitle
                  S_Senha
                  comboCliente.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no OBRAo de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstObras.Close
        Set rstObras = Nothing
End Sub


Private Sub masCepCobranca_GotFocus()
        masCepCobranca.SelLength = masCepCobranca.MaxLength
        masCepCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub masCepCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("CepCobranca", SSTabObras.Tab) Then txtEnderecoCobranca.SetFocus
        End If
End Sub

Private Sub masCepCobranca_LostFocus()
        masCepCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("Cep", SSTabObras.Tab) Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        With SSTabObras
            Select Case Index
                   Case 9: SToExit
                   Case 8
                        Select Case .Tab
                               Case 0: SToNew
                        End Select
                   Case 7
                        Select Case .Tab
                               Case 0: SToSave False
                        End Select
                   Case 6
                        Select Case .Tab
                               Case 0: SToExclude
                        End Select
                    Case 5: SToSearch
                    Case 4: SToReport
                    Case 3: SToLastRegister
                    Case 2: SToNextRegister
                    Case 1: SToPreviousRegister
                    Case 0: SToFirstRegister
            End Select
        End With
End Sub
Private Sub MSHFlexGrid_DblClick()
        On Error GoTo ErrorDblClick
        With MSHFlexGrid
             If .TextMatrix(.Row, 0) = vbNullString Then Exit Sub
             txtAutomatico = .TextMatrix(.Row, 0)
         End With
         
ErrorDblClick:

End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           If rstObras.RecordCount > 0 Then rstObras.MoveFirst
           rstObras.Find "ID_Obras=" & txtAutomatico.Text
           If Not rstObras.EOF Then SToLoad
        End If
                
        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
        txtBairro.SelLength = txtBairro.MaxLength
        txtBairro.BackColor = IniColorGoFocus
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidade.SetFocus
End Sub

Private Sub txtBairro_LostFocus()
        txtBairro.BackColor = IniColorLostFocus
End Sub


Private Sub txtBairroCobranca_GotFocus()
        txtBairroCobranca.SelLength = txtBairroCobranca.MaxLength
        txtBairroCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtBairroCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCidadeCobranca.SetFocus
End Sub

Private Sub txtBairroCobranca_LostFocus()
        txtBairroCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtCelular_GotFocus()
        With txtCelular
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelular_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtCelular_LostFocus()
         txtCelular.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidade_GotFocus()
        txtCidade.SelLength = txtCidade.MaxLength
        txtCidade.BackColor = IniColorGoFocus
End Sub

Private Sub txtCidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstado.SetFocus
End Sub

Private Sub txtCidade_LostFocus()
        txtCidade.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidadeCobranca_GotFocus()
        txtCidadeCobranca.SelLength = txtCidadeCobranca.MaxLength
        txtCidadeCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtCidadeCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstadoCobranca.SetFocus
End Sub

Private Sub txtCidadeCobranca_LostFocus()
        txtCidadeCobranca.BackColor = IniColorLostFocus
End Sub


Private Sub txtCEI_GotFocus()
        With txtCEI
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCEI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("CEI", SSTabObras.Tab) Then
              If Len(Trim(txtCEI.Text)) > 0 Then
                With rstObras
                       If .RecordCount > 0 Then .MoveFirst
                       .Find "CEI=" & txtCEI.Text
                       If Not .EOF Then
                          SToLoad
                       Else
                          SCloseAbas True
                       End If
                End With
              End If
              MasCep.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 46 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCEI_LostFocus()
        txtCEI.BackColor = IniColorLostFocus
End Sub


Private Sub txtComplemento_GotFocus()
        txtComplemento.SelLength = txtComplemento.MaxLength
        txtComplemento.BackColor = IniColorGoFocus
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
End Sub

Private Sub txtComplemento_LostFocus()
        txtComplemento.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplementoCobranca_GotFocus()
        txtComplementoCobranca.SelLength = txtComplementoCobranca.MaxLength
        txtComplementoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtComplementoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairroCobranca.SetFocus
End Sub

Private Sub txtComplementoCobranca_LostFocus()
        txtComplementoCobranca.BackColor = IniColorLostFocus
End Sub


Private Sub txtContato_GotFocus()
        With txtContato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContato_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtContato_LostFocus()
         txtContato.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtContato.SetFocus
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub


Private Sub txtEnderecoCobranca_GotFocus()
        txtEnderecoCobranca.SelLength = txtEnderecoCobranca.MaxLength
        txtEnderecoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtEnderecoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumeroCobranca.SetFocus
End Sub

Private Sub txtEnderecoCobranca_LostFocus()
        txtEnderecoCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstadoCobranca_GotFocus()
        txtEstadoCobranca.SelLength = txtEstadoCobranca.MaxLength
        txtEstadoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstadoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("EstadoCobranca", SSTabObras.Tab) Then txtObservacaoCobranca.SetFocus
        End If
End Sub

Private Sub txtEstadoCobranca_LostFocus()
        txtEstadoCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_GotFocus()
        txtEndereco.SelLength = txtEndereco.MaxLength
        txtEndereco.BackColor = IniColorGoFocus
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNro.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstado_GotFocus()
        txtEstado.SelLength = txtEstado.MaxLength
        txtEstado.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("Estado", SSTabObras.Tab) Then txtTelefone.SetFocus
        End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_GotFocus()
        txtFantasia.SelLength = txtFantasia.MaxLength
        txtFantasia.BackColor = IniColorGoFocus
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("Fantasia", SSTabObras.Tab) Then
              If Trim(vrtIDObras.Text) = vbNullString Then
                 S_Message "Procurando pelo Apelido..."
                    With rstObras
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "Fantasia='" & txtFantasia.Text & "'"
                           If Not .EOF Then
                              SToLoad
                           Else
                              SCloseAbas True
                           End If
                    End With
              End If
              txtCEI.SetFocus
           End If
        End If
        
        S_EndOFMessage
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone_GotFocus()
        With txtTelefone
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
        txtTelefone.BackColor = IniColorLostFocus
End Sub

Private Sub vrtIDObras_Change()
        SCloseAbas (Trim(vrtIDObras.Text) <> vbNullString)
End Sub


Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " " & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FObras("Nome", SSTabObras.Tab) Then
              If Trim(vrtIDObras.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstObras
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
                                 Else
                                    SCloseAbas True
                                 End If
                          End With
              End If
              txtFantasia.SetFocus
           End If
        End If
        
        S_EndOFMessage
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = txtNome.Text
End Sub

Private Sub txtNro_GotFocus()
        txtNro.SelLength = txtNro.MaxLength
        txtNro.BackColor = IniColorGoFocus
End Sub

Private Sub txtNro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtComplemento.SetFocus
     
End Sub

Private Sub txtNro_LostFocus()
        txtNro.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumeroCobranca_GotFocus()
        txtNumeroCobranca.SelLength = txtNumeroCobranca.MaxLength
        txtNumeroCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtNumeroCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComplementoCobranca.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNumeroCobranca_LostFocus()
        txtNumeroCobranca.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabObras.Tab = 1
           masCepCobranca.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoCobranca_GotFocus()
        txtObservacaoCobranca.SelLength = txtObservacaoCobranca.MaxLength
        txtObservacaoCobranca.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacaoCobranca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabObras.Tab = SSTabObras.Tab + 1
           masCepCobranca.SetFocus
        End If
End Sub

Private Sub vrtSituacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCEI.SetFocus
End Sub

