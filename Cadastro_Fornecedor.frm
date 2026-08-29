VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Cadastro_Fornecedor 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Fornecedores"
   ClientHeight    =   8295
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12750
   ForeColor       =   &H00808000&
   Icon            =   "Cadastro_Fornecedor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "Cadastro_Fornecedor.frx":0C9A
   ScaleHeight     =   8295
   ScaleWidth      =   12750
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11280
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   0
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   1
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
         Picture         =   "Cadastro_Fornecedor.frx":0E71
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   2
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
         Picture         =   "Cadastro_Fornecedor.frx":1049
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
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
         Picture         =   "Cadastro_Fornecedor.frx":1252
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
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
         Picture         =   "Cadastro_Fornecedor.frx":144F
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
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
         Picture         =   "Cadastro_Fornecedor.frx":1658
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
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
         Picture         =   "Cadastro_Fornecedor.frx":183F
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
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
         Picture         =   "Cadastro_Fornecedor.frx":19CA
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   8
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
         Picture         =   "Cadastro_Fornecedor.frx":1B64
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   9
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
         Picture         =   "Cadastro_Fornecedor.frx":1D70
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   10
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
         Picture         =   "Cadastro_Fornecedor.frx":1F4A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   12750
      _ExtentX        =   22490
      _ExtentY        =   1614
      BackColor       =   14737632
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Cadastro_Fornecedor.frx":213E
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10680
      TabIndex        =   12
      Top             =   7680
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
      Picture         =   "Cadastro_Fornecedor.frx":215A
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin TabDlg.SSTab SSTabFornecedores 
      Height          =   6615
      Left            =   30
      TabIndex        =   13
      Top             =   960
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   11668
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BackColor       =   8421504
      ForeColor       =   -2147483627
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Fornecedor"
      TabPicture(0)   =   "Cadastro_Fornecedor.frx":2343
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameRepresentante(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Compras"
      TabPicture(1)   =   "Cadastro_Fornecedor.frx":235F
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameEmpresas(0)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameRepresentante 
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
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   30
         Width           =   10815
         Begin VB.TextBox txtEmail 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   35
            Top             =   3240
            Width           =   8655
         End
         Begin VB.TextBox txtFantasia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   100
            TabIndex        =   34
            Top             =   720
            Width           =   7935
         End
         Begin VB.TextBox txtInscricaoEstadual 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   7080
            MaxLength       =   20
            TabIndex        =   33
            Top             =   1080
            Width           =   2295
         End
         Begin VB.TextBox txtCidade 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   32
            Top             =   2520
            Width           =   2295
         End
         Begin VB.TextBox txtBairro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   31
            Top             =   2520
            Width           =   2175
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
            Left            =   0
            MaxLength       =   20
            TabIndex        =   30
            Top             =   4440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtIDFornecedores 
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
            TabIndex        =   29
            Top             =   240
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   1140
            Left            =   1440
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   28
            Top             =   3615
            Width           =   8655
         End
         Begin VB.TextBox txtComplemento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   27
            Top             =   2160
            Width           =   6615
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8640
            MaxLength       =   5
            TabIndex        =   26
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtCnpj 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   25
            Top             =   1080
            Width           =   2295
         End
         Begin VB.TextBox txtNome 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   100
            TabIndex        =   24
            Top             =   360
            Width           =   7935
         End
         Begin VB.TextBox txtEndereco 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   23
            Top             =   1800
            Width           =   6615
         End
         Begin VB.TextBox txtTelefone1 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   22
            Top             =   2880
            Width           =   2175
         End
         Begin VB.TextBox txtTelefone2 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   21
            Top             =   2880
            Width           =   2295
         End
         Begin VB.TextBox txtCelular 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   50
            TabIndex        =   20
            Top             =   2880
            Width           =   1815
         End
         Begin VB.TextBox txtEstado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   2
            TabIndex        =   19
            Top             =   2520
            Width           =   615
         End
         Begin VB.CommandButton butCep 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   2640
            Picture         =   "Cadastro_Fornecedor.frx":237B
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdPesquisaCNPJ 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3720
            Picture         =   "Cadastro_Fornecedor.frx":4075
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1080
            Width           =   375
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1440
            TabIndex        =   36
            Top             =   1440
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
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
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "e-mail:"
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
            Left            =   660
            TabIndex        =   52
            ToolTipText     =   "Nome completo do cliente"
            Top             =   3240
            Width           =   690
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Apelido:"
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
            Index           =   32
            Left            =   555
            TabIndex        =   51
            ToolTipText     =   "Nome fantasia ou um apelido na qual se refere ao cliente..."
            Top             =   720
            Width           =   795
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "IE / RG:"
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
            Index           =   31
            Left            =   6240
            TabIndex        =   50
            ToolTipText     =   "Inscrição Estatual..."
            Top             =   1080
            Width           =   780
         End
         Begin VB.Label LabelRepresentante 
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
            Index           =   10
            Left            =   90
            TabIndex        =   49
            ToolTipText     =   "Observações gerais..."
            Top             =   3600
            Width           =   1260
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Compl.:"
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
            Left            =   600
            TabIndex        =   48
            ToolTipText     =   "Complemento do endereço (Ex: Apt, Bloco, andar etc...)"
            Top             =   2160
            Width           =   750
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   8160
            TabIndex        =   47
            ToolTipText     =   "Numero do endereço do cliente..."
            Top             =   1800
            Width           =   420
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   3960
            TabIndex        =   46
            ToolTipText     =   "Cidade onde se localiza o cliente..."
            Top             =   2520
            Width           =   750
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   7440
            TabIndex        =   45
            ToolTipText     =   "Estado onde se localiza o cliente..."
            Top             =   2520
            Width           =   765
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CNPJ / CPF:"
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
            Left            =   165
            TabIndex        =   44
            ToolTipText     =   "Código Nacional de pessoas Juridica..."
            Top             =   1080
            Width           =   1185
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   885
            TabIndex        =   43
            ToolTipText     =   "Código de endereçamento postal..."
            Top             =   1440
            Width           =   465
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   705
            TabIndex        =   42
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2520
            Width           =   645
         End
         Begin VB.Label LabelRepresentante 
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
            Left            =   345
            TabIndex        =   41
            ToolTipText     =   "Endereço completo do cliente..."
            Top             =   1800
            Width           =   1005
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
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
            Left            =   720
            TabIndex        =   40
            ToolTipText     =   "Nome completo do cliente"
            Top             =   360
            Width           =   630
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Telefone1: "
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
            Left            =   210
            TabIndex        =   39
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2880
            Width           =   1140
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Telefone2: "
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
            Left            =   3660
            TabIndex        =   38
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2880
            Width           =   1140
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Celular: "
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
            Left            =   7380
            TabIndex        =   37
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2880
            Width           =   825
         End
      End
      Begin VB.Frame FrameEmpresas 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808000&
         Height          =   6015
         Index           =   0
         Left            =   -74880
         TabIndex        =   14
         Top             =   45
         Width           =   10815
         Begin VB.TextBox Text1 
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
            Left            =   10680
            Locked          =   -1  'True
            TabIndex        =   15
            Top             =   1080
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridUltimasCompras 
            Height          =   5655
            Left            =   0
            TabIndex        =   53
            ToolTipText     =   "Ultimos pedidos do Fornecedor"
            Top             =   240
            Width           =   10740
            _ExtentX        =   18944
            _ExtentY        =   9975
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   12582912
            BackColorSel    =   16777215
            FocusRect       =   2
            AllowUserResizing=   1
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
      End
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   0
      Picture         =   "Cadastro_Fornecedor.frx":5D6F
      Top             =   7920
      Width           =   5700
   End
End
Attribute VB_Name = "Cadastro_Fornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstFornecedores As New ADODB.Recordset
Dim rstComprasFornecedores As New ADODB.Recordset
Dim Flag As Boolean

Private Sub STitle()
        With MSHFlexGridUltimasCompras
             .Clear: .Rows = 2: .Cols = 8: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Pedido": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignLeftCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .Text = "Data Aprovação": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Emitido Por.": .ColWidth(4) = 1800: .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .Text = "Aprovado Por": .ColWidth(5) = 1800: .ColAlignment(5) = flexAlignLeftCenter
             .Col = 6: .Text = "Valor": .ColWidth(6) = 1600: .ColAlignment(6) = flexAlignRightCenter
             .Col = 7: .Text = "Status": .ColWidth(7) = 1800: .ColAlignment(7) = flexAlignCenterCenter
             .Row = 1: .Col = 2
         End With
End Sub

Private Sub SComprasFornecedor()
        On Error GoTo SErrorCompras
        Let SqlView = "SELECT ID_PedidoCompra, ID_Fornecedor, DataEmissao, Elaborado, DataAprovacao, Status, AprovadoPor, DataAprovacao, TotalPedido" & _
                      " From Manutencao_PedidosCompra " & _
                      "  Where Manutencao_PedidosCompra.FlagExclusao = False and ID_Fornecedor =  " & txtIDFornecedores.Text & _
                      "  ORDER BY Manutencao_PedidosCompra.ID_PedidoCompra DESC "

        Set rstComprasFornecedores = CreateObject("ADODB.Recordset")
        Set rstComprasFornecedores.ActiveConnection = CnnConexao
            rstComprasFornecedores.Open SqlView, , adOpenForwardOnly, adLockReadOnly
        With rstComprasFornecedores
            STitle
            Do While Not .EOF
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 0) = !ID_PedidoCompra
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 1) = IIf(IsNull(!ID_PedidoCompra), vbNullString, !ID_PedidoCompra)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 2) = IIf(IsNull(!DataEmissao), vbNullString, !DataEmissao)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 3) = IIf(IsNull(!DataAprovacao), vbNullString, !DataAprovacao)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 4) = IIf(IsNull(!Elaborado), vbNullString, !Elaborado)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 5) = IIf(IsNull(!AprovadoPor), vbNullString, !AprovadoPor)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 6) = Format(IIf(IsNull(!TotalPedido), 0, !TotalPedido), cMaskCurrency)
                    MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Rows - 1, 7) = IIf(IsNull(!status), "EM DIGITAÇÃO", !status)
                    S_FlexGridColor MSHFlexGridUltimasCompras
                    MSHFlexGridUltimasCompras.AddItem vbNullString
                    .MoveNext
            Loop
            rstComprasFornecedores.Close
            Set rstComprasFornecedores = Nothing
        End With
        
SErrorCompras:
        S_EndOFMessage
End Sub

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "FORN_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "FORN_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "FORN_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "FORN_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "FORN_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "FORN_NEW")

End Function
Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
        S_Senha
End Sub

Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabFornecedores
            .TabEnabled(1) = argFlag
        End With
End Sub

Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstFornecedores.Close
          Set rstFornecedores = CreateObject("ADODB.RecordSet")
          Set rstFornecedores.ActiveConnection = CnnConexao
              rstFornecedores.Open argView, , adOpenKeyset, adCmdTable
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Fornecedores"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Fornecedores"
            .PassVarWhoCheck = "Selecione aqui todos os Fornecedores"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPReturn_CadastroFornecedores_Code", "SPReturn_CadastroFornecedores")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Fornecedor"
            .Show
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstFornecedores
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

Private Function FFornecedores(aField As String, aAba As Integer) As Boolean
        
        Let Flag = True
        
        SSTabFornecedores.Tab = aAba
        Select Case aField
               Case "Email"
                    If Trim(txtEmail) <> vbNullString Then
                       If Not Is_Email(txtEmail.Text) Then
                          S_ErroBox "Caracter que compõem o e-mail está incorreto", _
                                    "Foi localizado na sentença do e-mail algum caracter que não corresponde a forma padrão do e-mail.  Verifique a escrita do e-mail.", _
                                    "Validações de Campos"
                          Flag = False
                        End If
                    End If
               Case "Cep"
                    If Trim(MasCep.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                   "Este campo aceita somente NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
                          End If
                       End If
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Nome não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "Cnpj"
                    If Trim(txtCnpj.Text) <> vbNullString Then
                        If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                           If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                              If IniValidationCpf Then
                                 S_ErroBox "O CPF é invalido", _
                                          "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                          "Validação de Campos - CPF..."
                                 Flag = False
                              End If
                           Else
                              If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
                           End If
                        Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                              If IniValidationCnpj Then
                                 S_ErroBox "O CNPJ é invalido", _
                                          "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                          "Validação de Campos"
                                 Flag = False
                              End If
                           Else
                              If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left(txtCnpj.Text, 2) + "." + Mid(txtCnpj.Text, 3, 3) + "." + Mid(txtCnpj.Text, 6, 3) + "/" + Mid(txtCnpj.Text, 9, 4) + "-" + Right(txtCnpj.Text, 2)
                           End If
                        End If
                    End If
               Case "Estado"
                    If Trim(txtEstado.Text) <> vbNullString Then
                       Flag = is_States(txtEstado.Text)
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": txtEmail.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
           End Select
        End If
        FFornecedores = Flag
End Function

Private Sub SToLastRegister()
         If F_NavigateRegister(rstFornecedores, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstFornecedores, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstFornecedores, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstFornecedores, MOVE_FIRST, Me) Then SToLoad
End Sub
               
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Cadastro_Fornecedor|ID_Fornecedor/Fantasia/Nome|ID_Fornecedor/Fantasia/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
              .PassVarWhoSql = "SP_ReturnFornecedores"
             .Show
        End With
        
        S_EndOFMessage
End Sub


Private Sub SToExclude()
      
        On Error GoTo errGoSToExclude
        If Trim(txtIDFornecedores.Text) = vbNullString Then
           S_ErroBox "Sem Fornecedor ativo...", _
                    "Para poder excluir é necessário que o Fornecedor esteja ativo em tela.", _
                    "Exclusão cancelada..."
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir este Fornecedor?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
        If F_ExcludeRegister("Cadastro_Fornecedor", txtIDFornecedores.Text, "Fornecedor") Then
           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
        Else
           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
        End If
        SOpenTable SqlView, True
        SToNew

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
       
        On Error GoTo GoSToSave
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FFornecedores("Cnpj", 0) Then Exit Sub
                If Not FFornecedores("Nome", 0) Then Exit Sub
                If Not FFornecedores("Email", 0) Then Exit Sub
                If Not FFornecedores("Estado", 0) Then Exit Sub
                        
        S_Message "Gravando..."
                With rstFornecedores
                        If Trim(txtIDFornecedores.Text) = vbNullString Then
                           .AddNew
                        Else
                            If .RecordCount > 0 Then .MoveFirst
                            .Find "ID_Fornecedor=" & txtIDFornecedores.Text
                            If Not .EOF Then
                               If MsgBox("Fornecedor já existe. Deseja alterar?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        
                        'aba 0
                        !ID_Empresa = EmpresaID
                        !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                        !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                        !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                        !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                        !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                        !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                        !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                        !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                        !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                        !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                        !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                        !Telefone1 = IIf(Trim(txtTelefone1.Text) = vbNullString, Null, txtTelefone1.Text)
                        !Telefone2 = IIf(Trim(txtTelefone2.Text) = vbNullString, Null, txtTelefone2.Text)
                        !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                        !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                            
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        txtIDFornecedores.Text = !ID_Fornecedor
                        Rem ***
                        
                        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        If Not argFlag Then SPosicionamento
                        Rem ***
                 End With

GoSToSave:
        S_EndOFMessage
    
End Sub


Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
                    Dim Controles As Control
                    For Each Controles In Me.Controls
                        If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                    Next
                    
                    MasCep.Text = cMaskCepText
        
        txtNome.SetFocus
        S_ShotCutKeyBaseboard rstFornecedores.AbsolutePosition, rstFornecedores.RecordCount, Me
        SSTabFornecedores.Tab = 0
        txtNome.SetFocus
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
         
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstFornecedores
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Banco de Dados de Fornecedores está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                txtIDFornecedores.Text = !ID_Fornecedor
                If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                If Not IsNull(!Nome) Then txtNome.Text = !Nome
                If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                If Not IsNull(!cep) Then MasCep.Text = Left(!cep, 5) & "-" & Right(!cep, 3)
                If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                If Not IsNull(!numero) Then txtNro.Text = !numero
                If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                If Not IsNull(!email) Then txtEmail.Text = !email
                If Not IsNull(!Telefone1) Then txtTelefone1.Text = !Telefone1
                If Not IsNull(!Telefone2) Then txtTelefone2.Text = !Telefone2
                If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                If Not IsNull(!email) Then txtEmail.Text = !email
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                
                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        SComprasFornecedor
        
        txtNome.SetFocus
errGoSToLoad:
        S_EndOFMessage
End Sub


Private Sub butCep_Click()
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

Private Sub CommandButtonRodape_Click(Index As Integer)
        With SSTabFornecedores
             Select Case Index
                    Case 2
                         If .Tab + 1 < .Tabs Then
                            .Tab = .Tab + 1
                         End If
                    Case 3
                         If .Tab - 1 > -1 Then
                            .Tab = .Tab - 1
                         End If
            End Select
        End With
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub cmdPesquisaCNPJ_Click()
   On Error GoTo ErroConsultaSefaz
   
        If txtCnpj.Text = "" Then Exit Sub
        If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
           S_ErroBox "Não é possivel fazer consulta de CPF na receita Federal, apenas CNPJ.", "Informe um CNPJ para pesquisa", "Consistência de Dados..."
           txtCnpj.SetFocus
           Exit Sub
        
        End If
        
        If Not FFornecedores("Cnpj", SSTabFornecedores.Tab) Then Exit Sub
        
        Dim DadosCliente As String
        Dim Dados() As String
        DadosCliente = consultarCadastroContribuinte("32588813000130", EstadoEmpresa, F_OnlyNumbers(txtCnpj.Text), "CNPJ")
        
        'txtNome.Text = LerDadosJSON(DadosCliente, "xNome", "", "")

        DadosCliente = Replace(DadosCliente, ",", ":")
        DadosCliente = Replace(DadosCliente, """", "")
        Dados = Split(DadosCliente, ":")

        txtNome.Text = Dados(37)
        txtFantasia.Text = Dados(37)
        txtEstado.Text = Dados(29)
        txtInscricaoEstadual.Text = Dados(25)
        MasCep.Mask = vbNullString: MasCep.Text = vbNullString
        If InStr(1, DadosCliente, "xCpl") Then
            MasCep.Text = Left(Dados(61), 8)
        Else
            MasCep.Text = Left(Dados(58), 8)
        End If
        txtEndereco.Text = Dados(48)
        txtComplemento.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(53), vbNullString)
        txtNro.Text = Dados(50)
        txtBairro.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(55), Dados(52))
        txtCidade.Text = IIf(InStr(1, DadosCliente, "xCpl"), Dados(59), Dados(56))

        S_EndOFMessage
        
        Exit Sub
       
ErroConsultaSefaz:
       S_ErroBox "Erro na consulta ao SEFAZ.", "CNPJ não encontrado, verifique dados digitados", "Consistência de Dados..."
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        With SSTabFornecedores
            Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "FORN_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "FORN_SEARCH") Then SToSearch
                   Case vbKeyF6: If F_Password(IDUsuario, "FORN_EXCLUDE") Then SToExclude
                   Case vbKeyF7
                        Select Case .Tab
                               Case 0:  If F_Password(IDUsuario, "FORN_SAVE") Then SToSave False
                        End Select
                   Case vbKeyF8
                        Select Case .Tab
                               Case 0: If F_Password(IDUsuario, "FORN_NEW") Then SToNew
                        End Select
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "FORN_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
                   Case vbKeyControl
                            .Tab = Choose(.Tab + 1, 1, 2, 0)
            End Select
        End With
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
                  
        S_Message "Acionando Janela de Fornecedores..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Fornecedores.", "Fornecedor", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Fornecedor") Then GoTo GoF_ResearchTables
                  
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Fornecedor " & _
                                "Where Cadastro_Fornecedor.FlagExclusao=False " & _
                                "Order By Cadastro_Fornecedor.Nome"
                                             
        S_Message "Abrindo o arquivo de Fornecedores..."
                  Set rstFornecedores = CreateObject("ADODB.RecordSet")
                  Set rstFornecedores.ActiveConnection = CnnConexao
                      rstFornecedores.Open SqlView, , adOpenKeyset, adCmdTable
                    
        S_Message "Configuração local..."
                  S_LockButton Me, False
                  SSTabFornecedores.Tab = 0
                  S_ShotCutKeyBaseboard rstFornecedores.AbsolutePosition, rstFornecedores.RecordCount, Me
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        S_Senha
        txtNome.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstFornecedores.Close
        Set rstFornecedores = Nothing
End Sub


Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Cep", SSTabFornecedores.Tab) Then txtEndereco.SetFocus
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
        
        With SSTabFornecedores
            Select Case Index
                   Case 9: SToExit
                   Case 8: SToNew
                   Case 7: SToSave False
                   Case 6: SToExclude
                   Case 5: SToSearch
                   Case 4: SToReport
                   Case 3: SToLastRegister
                   Case 2: SToNextRegister
                   Case 1: SToPreviousRegister
                   Case 0: SToFirstRegister
            End Select
        End With
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub


Private Sub MSHFlexGridUltimasCompras_Click()
        If MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Row, 0) <> vbNullString Then
                ManutencaoPedidosCompra.vrtCarregaPedido.Text = MSHFlexGridUltimasCompras.TextMatrix(MSHFlexGridUltimasCompras.Row, 0)
        End If
End Sub

Private Sub SSTabFornecedores_Click(PreviousTab As Integer)
           Select Case SSTabFornecedores.Tab
                    Case 0
                         mctopbannerTela.BannerCaption = "Cadastro de Fornecedores"
                         txtNome.SetFocus
           End Select
End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
            With rstFornecedores
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_Fornecedor=" & txtAutomatico.Text
                   If Not .EOF Then SToLoad
            End With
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

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Cnpj", SSTabFornecedores.Tab) Then
              With rstFornecedores
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "Cnpj='" & txtCnpj.Text & "'"
                     If Not .EOF Then
                        SToLoad
                     Else
                        SCloseAbas True
                     End If
              End With
              txtInscricaoEstadual.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpj_LostFocus()
        txtCnpj.BackColor = IniColorLostFocus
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

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If FFornecedores("Email", 0) Then txtObservacao.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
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
           If FFornecedores("Estado", SSTabFornecedores.Tab) Then txtTelefone1.SetFocus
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
           If FFornecedores("Fantasia", SSTabFornecedores.Tab) Then
              If Trim(txtIDFornecedores.Text) = vbNullString Then
                 S_Message "Procurando pelo Fantasia..."
                          With rstFornecedores
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Fantasia='" & txtFantasia.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
                                 Else
                                    SCloseAbas True
                                 End If
                          End With
                 S_EndOFMessage
              End If
              txtCnpj.SetFocus
           End If
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDFornecedores_Change()
        SCloseAbas (Trim(txtIDFornecedores.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MasCep.SetFocus
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Nome", SSTabFornecedores.Tab) Then
              If Trim(txtIDFornecedores.Text) = vbNullString Then
                    With rstFornecedores
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "Nome='" & txtNome.Text & "'"
                           If Not .EOF Then
                              SToLoad
                           Else
                              SCloseAbas True
                           End If
                    End With
                    S_EndOFMessage
              End If
              txtFantasia.SetFocus
           End If
        End If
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


Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave True
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtTelefone1_GotFocus()
        With txtTelefone1
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtTelefone2.SetFocus
End Sub

Private Sub txtTelefone1_LostFocus()
        txtTelefone1.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone2_GotFocus()
        With txtTelefone2
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone2_LostFocus()
        txtTelefone2.BackColor = IniColorLostFocus
End Sub
