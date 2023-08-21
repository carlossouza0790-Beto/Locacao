VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasProdutoLocalEstoque 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Cadastro de Local Estoque"
   ClientHeight    =   7575
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12180
   ForeColor       =   &H00808000&
   Icon            =   "Vendas_ProdutoLocalEstoque.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7575
   ScaleWidth      =   12180
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10680
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   58
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   59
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":0CCA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   720
         TabIndex        =   60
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":191C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   -120
         TabIndex        =   61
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":256E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   62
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":4278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   63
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":50CA
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   64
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":53E4
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   65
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":5836
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   66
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":6118
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   67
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":656A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   68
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":71BC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   0
         TabIndex        =   69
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
         Picture         =   "Vendas_ProdutoLocalEstoque.frx":7E0E
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   240
      ScaleHeight     =   315
      ScaleWidth      =   195
      TabIndex        =   34
      Top             =   4080
      Visible         =   0   'False
      Width           =   255
   End
   Begin TabDlg.SSTab SSTabLocalEstoque 
      Height          =   6255
      Left            =   60
      TabIndex        =   13
      Top             =   915
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   11033
      _Version        =   393216
      TabOrientation  =   1
      TabHeight       =   706
      BackColor       =   12632256
      ForeColor       =   8388608
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Local de Estoque"
      TabPicture(0)   =   "Vendas_ProdutoLocalEstoque.frx":7F6D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCliente(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Contatos"
      TabPicture(1)   =   "Vendas_ProdutoLocalEstoque.frx":7F89
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameEmpresas(2)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "e-Mails"
      TabPicture(2)   =   "Vendas_ProdutoLocalEstoque.frx":7FA5
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameEmpresas(1)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin VB.Frame FrameEmpresas 
         Caption         =   "e-Mails"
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
         Height          =   5655
         Index           =   1
         Left            =   -74880
         TabIndex        =   47
         Top             =   90
         Width           =   10215
         Begin VB.TextBox txtHomePage 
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
            Left            =   5760
            MaxLength       =   100
            TabIndex        =   51
            Top             =   600
            Width           =   3735
         End
         Begin VB.TextBox txtEmail 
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
            MaxLength       =   100
            TabIndex        =   50
            Top             =   600
            Width           =   3735
         End
         Begin VB.TextBox txtDestinatario 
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
            Left            =   120
            MaxLength       =   20
            TabIndex        =   49
            Top             =   600
            Width           =   1935
         End
         Begin VB.TextBox txtIDEmail 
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
            Left            =   9480
            Locked          =   -1  'True
            TabIndex        =   48
            Top             =   960
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSComctlLib.ListView ListViewEmail 
            Height          =   4575
            Left            =   120
            TabIndex        =   52
            Top             =   960
            Width           =   9375
            _ExtentX        =   16536
            _ExtentY        =   8070
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            HoverSelection  =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   0
            Left            =   9600
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":7FC1
            Top             =   240
            Width           =   480
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Homepage:"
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
            Index           =   14
            Left            =   5760
            TabIndex        =   55
            Top             =   360
            Width           =   1110
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "e-Mail:"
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
            Index           =   15
            Left            =   2040
            TabIndex        =   54
            Top             =   360
            Width           =   690
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome do Contato:"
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
            Index           =   16
            Left            =   120
            TabIndex        =   53
            Top             =   360
            Width           =   1815
         End
      End
      Begin VB.Frame FrameEmpresas 
         Caption         =   "Contatos"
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
         Height          =   5655
         Index           =   2
         Left            =   -74880
         TabIndex        =   35
         Top             =   90
         Width           =   10215
         Begin VB.CommandButton CommandButtonContatos 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   6000
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":888B
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   600
            Width           =   375
         End
         Begin VB.TextBox txtNomeContato 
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
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   38
            Top             =   600
            Width           =   2655
         End
         Begin VB.TextBox txtObservacaoContato 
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
            Left            =   6360
            MaxLength       =   20
            TabIndex        =   37
            Top             =   600
            Width           =   3135
         End
         Begin VB.TextBox txtIDContato 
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
            Left            =   9480
            Locked          =   -1  'True
            TabIndex        =   36
            Top             =   1080
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSMask.MaskEdBox MaskDescricao 
            Height          =   300
            Left            =   1440
            TabIndex        =   40
            Top             =   600
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   529
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSComctlLib.ListView ListViewContatos 
            Height          =   4575
            Left            =   120
            TabIndex        =   41
            Top             =   960
            Width           =   9375
            _ExtentX        =   16536
            _ExtentY        =   8070
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            HoverSelection  =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin SimpleCombo.Combo ComboTipoContato 
            Height          =   315
            Left            =   120
            TabIndex        =   42
            Top             =   600
            Width           =   1335
            _ExtentX        =   2355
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
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   2
            Left            =   9600
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":A585
            Top             =   240
            Width           =   480
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo:"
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
            Index           =   10
            Left            =   120
            TabIndex        =   46
            Top             =   360
            Width           =   510
         End
         Begin VB.Label labEmpresa 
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   11
            Left            =   1440
            TabIndex        =   45
            Top             =   360
            Width           =   1050
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome do Contato:"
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
            Index           =   12
            Left            =   3360
            TabIndex        =   44
            Top             =   360
            Width           =   1815
         End
         Begin VB.Label labEmpresa 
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   13
            Left            =   6360
            TabIndex        =   43
            Top             =   360
            Width           =   1260
         End
      End
      Begin VB.Frame FrameCliente 
         Caption         =   "Local de Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   5655
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   75
         Width           =   10215
         Begin VB.TextBox txtCodigo 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   0
            Top             =   360
            Width           =   1215
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   0
            Left            =   9720
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":A88F
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   4
            Left            =   2640
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":C589
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   3600
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   3
            Left            =   4200
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":E283
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   3240
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   2
            Left            =   4200
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":FF7D
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   2880
            Width           =   375
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1920
            TabIndex        =   5
            Top             =   1800
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   9
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "#####-###"
            PromptChar      =   "_"
         End
         Begin VB.TextBox txtFantasia 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   4
            Top             =   1440
            Width           =   3015
         End
         Begin VB.TextBox txtInscricaoEstadual 
            Alignment       =   1  'Right Justify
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
            Left            =   7560
            MaxLength       =   20
            TabIndex        =   2
            Top             =   720
            Width           =   2535
         End
         Begin VB.TextBox txtEstado 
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
            Left            =   1920
            MaxLength       =   2
            TabIndex        =   11
            Top             =   3600
            Width           =   735
         End
         Begin VB.TextBox txtCidade 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   10
            Top             =   3240
            Width           =   2295
         End
         Begin VB.TextBox txtBairro 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   9
            Top             =   2880
            Width           =   2295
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
            TabIndex        =   24
            Top             =   1440
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtIDLocalEstoque 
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
            TabIndex        =   23
            Top             =   3600
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.TextBox txtObservacao 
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
            Height          =   1500
            Left            =   1920
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   12
            Top             =   3975
            Width           =   8175
         End
         Begin VB.TextBox txtComplemento 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   8
            Top             =   2520
            Width           =   6615
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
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
            Left            =   9000
            MaxLength       =   10
            TabIndex        =   7
            Top             =   2160
            Width           =   1095
         End
         Begin VB.TextBox txtCnpj 
            Alignment       =   1  'Right Justify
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
            Left            =   1920
            MaxLength       =   20
            TabIndex        =   1
            Top             =   720
            Width           =   3015
         End
         Begin VB.TextBox txtNome 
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
            Left            =   1920
            MaxLength       =   50
            TabIndex        =   3
            Top             =   1080
            Width           =   7815
         End
         Begin VB.TextBox txtEndereco 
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
            Left            =   1920
            MaxLength       =   100
            TabIndex        =   6
            Top             =   2160
            Width           =   6615
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Código:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   18
            Left            =   945
            TabIndex        =   33
            Top             =   360
            Width           =   825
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   7
            Left            =   1080
            TabIndex        =   32
            Top             =   3600
            Width           =   765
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   5
            Left            =   8595
            TabIndex        =   31
            Top             =   2160
            Width           =   420
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Apelido:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   32
            Left            =   885
            TabIndex        =   26
            Top             =   1440
            Width           =   885
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "RG/Inscrição Estadual:"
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
            Index           =   31
            Left            =   5220
            TabIndex        =   25
            Top             =   720
            Width           =   2250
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
            ForeColor       =   &H00800000&
            Height          =   240
            Left            =   585
            TabIndex        =   22
            Top             =   3960
            Width           =   1260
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   6
            Left            =   405
            TabIndex        =   21
            Top             =   2520
            Width           =   1410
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   8
            Left            =   1065
            TabIndex        =   20
            Top             =   3240
            Width           =   750
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CPF/CNPJ:"
            BeginProperty Font 
               Name            =   "Verdana"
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
            Left            =   600
            TabIndex        =   19
            Top             =   720
            Width           =   1170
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   3
            Left            =   1350
            TabIndex        =   18
            Top             =   1800
            Width           =   465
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   9
            Left            =   1170
            TabIndex        =   17
            Top             =   2880
            Width           =   645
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   4
            Left            =   810
            TabIndex        =   16
            Top             =   2160
            Width           =   1005
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
            BeginProperty Font 
               Name            =   "Verdana"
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
            Left            =   1065
            TabIndex        =   15
            Top             =   1080
            Width           =   705
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   1000
            Left            =   9600
            Picture         =   "Vendas_ProdutoLocalEstoque.frx":11C77
            Top             =   240
            Width           =   480
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Width           =   12180
      _ExtentX        =   21484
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
      Picture         =   "Vendas_ProdutoLocalEstoque.frx":12941
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10680
      TabIndex        =   57
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7200
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Vendas_ProdutoLocalEstoque.frx":1295D
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   12240
      Y1              =   7200
      Y2              =   7200
   End
End
Attribute VB_Name = "VendasProdutoLocalEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim CountAll As Integer

Dim rstLocalEstoque As New ADODB.Recordset
Dim rstLocalEstoqueContatos As New ADODB.Recordset
Dim rstLocalEstoqueEmails As New ADODB.Recordset

Dim SqlViewCliente As String
Dim SqlViewClienteContato As String
Dim SqlViewClienteEmail As String

Dim FlagSave As Boolean

Dim VersaoWin As String
Dim InstrucaoFind As String
Dim LiContatosID As ListItem
Dim LiEmailID As ListItem
Dim CountControl As Integer

Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabLocalEstoque
            .TabEnabled(1) = argFlag
            .TabEnabled(2) = argFlag
        End With
        
        CommandButtonRodape(2).Enabled = argFlag
        CommandButtonRodape(3).Enabled = argFlag
End Sub

Private Sub SCombos()
        S_Message "Carregando o Tipo Contato..."
                  Dim rstComboContatos As New ADODB.Recordset
                  Dim SqlViewComboContatos As String
                  
                  Let SqlViewComboContatos = "SysTemTabelaCbo_TipoContato"
                  Set rstComboContatos = CreateObject("ADODB.RecordSet")
                  Set rstComboContatos.ActiveConnection = CnnConexao
                  rstComboContatos.Open SqlViewComboContatos, , adOpenForwardOnly, adLockReadOnly
                  With rstComboContatos
                       If .RecordCount > 0 Then .MoveFirst
                       ComboTipoContato.DataArray = .GetRows(.RecordCount)
                       ComboTipoContato.ID = 1
                       .Close
                       Set rstComboContatos = Nothing
                  End With
                            

        S_EndOFMessage
End Sub

Private Sub SViewContato()
        Dim Criterio As String
        
        With ListViewContatos
             Let Criterio = "ID_Contatos=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With
        
        With rstLocalEstoqueContatos
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoadContato
        End With
End Sub

Private Sub SViewEmail()
        Dim Criterio As String
        
        With ListViewEmail
             Let Criterio = "ID_Email=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With
        
        With rstLocalEstoqueEmails
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoadEmail
        End With
End Sub

Private Sub SListViewGradeEmail()
        With txtIDLocalEstoque
            If Trim(.Text) = vbNullString Then
               .Text = 0
            End If
        End With
        
        S_Message "Carregando Consulta..."
                  Dim Cmd As New ADODB.Command
                  Dim rstListViewEmail As New ADODB.Recordset
           
                  Set Cmd.ActiveConnection = CnnConexao
                  Cmd.CommandText = "SPVendas_ListViewProdutosLocalEstoqueEmail"
                  Set rstListViewEmail = Cmd.Execute(, Array(EmpresaID, txtIDLocalEstoque.Text), adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                    With ListViewEmail
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Nome do Destinatário", 1890, lvwColumnLeft
                           .ColumnHeaders.Add , , "e-Mail", 3740, lvwColumnLeft
                           .ColumnHeaders.Add , , "Homepage", 3500, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewEmail
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiEmailID = ListViewEmail.ListItems.Add(, "ID" & Str(!ID_Email), !ID_Email)
                                   LiEmailID.SubItems(1) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                   LiEmailID.SubItems(2) = IIf(IsNull(!Email), vbNullString, !Email)
                                   LiEmailID.SubItems(3) = IIf(IsNull(!Homepage), vbNullString, !Homepage)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewEmail.Close
        Set rstListViewEmail = Nothing
        S_ListViewColor Me, ListViewEmail, PictureBg
        S_EndOFMessage
End Sub

Private Sub SListViewGradeContato()
        With txtIDLocalEstoque
            If Trim(.Text) = vbNullString Then
               .Text = 0
            End If
        End With
        
        S_Message "Carregando Consulta..."
                  Dim Cmd As New ADODB.Command
                  Dim rstListViewContato As New ADODB.Recordset
           
                  Set Cmd.ActiveConnection = CnnConexao
                  Cmd.CommandText = "SPVendas_ListViewProdutosLocalEstoqueContatos"
                  Set rstListViewContato = Cmd.Execute(, Array(EmpresaID, Val(txtIDLocalEstoque.Text)), adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                    With ListViewContatos
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Tipo", 1300, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 1940, lvwColumnLeft
                           .ColumnHeaders.Add , , "Nome do Contato", 3000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Observação", 2800, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewContato
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiContatosID = ListViewContatos.ListItems.Add(, "ID" & Str(!ID_Contatos), !ID_Contatos)
                                   LiContatosID.SubItems(1) = IIf(IsNull(!TipoDescricao), vbNullString, !TipoDescricao)
                                   LiContatosID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   LiContatosID.SubItems(3) = IIf(IsNull(!Contato), vbNullString, !Contato)
                                   LiContatosID.SubItems(4) = IIf(IsNull(!Observacao), vbNullString, !Observacao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewContato.Close
        Set rstListViewContato = Nothing
        S_ListViewColor Me, ListViewContatos, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o código do Local.", "Busca pelo Código do Local.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstLocalEstoque
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Cliente=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Local foi encontrada com o código pedido.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é código do Cliente.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub

Private Function FNextCodigo() As Integer
          With rstLocalEstoque
                 .MoveFirst
                 .MoveLast
                 FNextCodigo = !ID_Cliente + 1
                 .MoveFirst
          End With
End Function

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstLocalEstoque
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

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "txtnome": CommandButtonTable(0).Value = True
                   Case "mascep": CommandButtonTable(1).Value = True
                   Case "txtbairro": CommandButtonTable(2).Value = True
                   Case "txtcidade": CommandButtonTable(3).Value = True
                   Case "txtestado": CommandButtonTable(4).Value = True
          End Select
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "LocalEstoque"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Locais de Estoque"
            .PassVarWhoCheck = "Selecione aqui todos os Locais de Estoque"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPVendas_ReturnProdutoLocalEstoque_Code", "SPVendas_ReturnProdutoLocalEstoque")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_LocalEstoque"
            .Show
        End With
End Sub

Private Function FLocalEstoque(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        SSTabLocalEstoque.Tab = aAba
        Select Case aField
'               Case "InscricaoEstadual"
'                    If IniValidationStateRegistration Then
'                       If Trim(txtEstado.Text) <> vbNullString And Trim(txtInscricaoEstadual.Text) <> vbNullString Then
'                          If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
'                             S_ErroBox "Inscrição Estadual não é valida...", _
'                                       "Verifique se o estado e corresponde a inscrição estadual.", _
'                                       "Validação da Inscrição Estadual..."
'                             Flag = False
'                          End If
'                      End If
'                    End If
               Case "Destinatario"
                    If Trim(txtDestinatario.Text) = vbNullString Then
                        S_ErroBox "Não foi informado o Destinatário.", _
                                  "Informe um destinatário.", _
                                  "Validação de tipos"
                        Flag = False
                    End If
               Case "Tipo"
                    If ComboTipoContato.ID = 0 Then
                        S_ErroBox "Não foi escolhido um tipo", _
                                  "Informe um tipo.", _
                                  "Validação de tipos"
                        Flag = True
                    End If
               Case "Email"
                     If Trim(txtEmail.Text) <> vbNullString Then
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
                                   "Este campo é comCliente somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep And Trim(txtEndereco.Text) = vbNullString Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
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
               Case "Cnpj"
                    If Trim(txtCnpj.Text) = vbNullString Then
                       S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, porisso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If IniValidationCnpj Then
                       If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                          If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                             S_ErroBox "O CPF é invalido", _
                                           "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                           "Validação de Campos - CPF..."
                             Flag = False
                          Else
                              If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
                          End If
                       Else
                           If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                              S_ErroBox "O CNPJ é invalido", _
                                            "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                            "Validação de Campos"
                              Flag = False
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
                  'Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "Destinatario": txtDestinatario.SetFocus
                  Case "Tipo": ComboTipoContato.SetFocus
                  Case "Email": txtEmail.SetFocus
                  Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
           End Select
        End If
        FLocalEstoque = Flag
End Function

Private Sub SToRubber()
        Let CountAll = 0

        Select Case SSTabLocalEstoque.Tab
               Case 0
                    txtCodigo.Text = vbNullString
                    txtCnpj.Text = vbNullString
                    txtInscricaoEstadual.Text = vbNullString
                    txtNome.Text = vbNullString
                    txtFantasia.Text = vbNullString
                    MasCep.Text = cMaskCepText
                    txtEndereco.Text = vbNullString
                    txtNro.Text = vbNullString
                    txtComplemento.Text = vbNullString
                    txtBairro.Text = vbNullString
                    txtEstado.Text = vbNullString
                    txtObservacao.Text = vbNullString
               Case 1
                    ComboTipoContato.ID = 0
                    MaskDescricao.Text = cMaskPhoneText
                    txtNomeContato.Text = vbNullString
                    txtObservacaoContato.Text = vbNullString
               Case 2
                    txtDestinatario.Text = vbNullString
                    txtEmail.Text = vbNullString
                    txtHomePage.Text = vbNullString
        End Select
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstLocalEstoque, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstLocalEstoque, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstLocalEstoque, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstLocalEstoque, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Vendas_ProdutosLocalEstoque|ID_LocalEstoque/Fantasia/Nome|ID_LocalEstoque/Apelido/Nome|1|2"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "ID"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        Dim Flag As Boolean

        If Trim(txtIDLocalEstoque.Text) = vbNullString Then
           S_ErroBox "Sem Local de Estoque ativo...", _
                     "Para poder excluir é necessário que o Local de Estoque esteja ativo em tela.", _
                     "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir este Local de Estoque ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                    If F_ExcludeRegister("Vendas_ProdutosLocalEstoque", txtIDLocalEstoque.Text, "LocalEstoque") Then
                       If F_ExcludeInTable("Vendas_ProdutosLocalEstoqueContatos", "ID_LocalEstoque", txtIDLocalEstoque.Text) Then
                          S_Message "Contatos Excluidos"
                       End If
                       If F_ExcludeInTable("Vendas_ProdutosLocalEstoqueEmails", "ID_LocalEstoque", txtIDLocalEstoque.Text) Then
                          S_Message "e-Mails Excluidos"
                       End If
                       MsgBox "Exclusão concluída com sucesso...", vbExclamation, "Exclusão de Registro"
                       SToNew
                       rstLocalEstoque.Requery
                    Else
                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                    End If
                    SPosicionamento

GoSToExclude:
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

Private Sub SToSave(argFlag As Boolean)
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim AbaAtual As Integer
        Let AbaAtual = SSTabLocalEstoque.Tab
        Dim Resposta As Boolean

        S_Message "Consistindo dos dados para gravação..."
                  If Not FLocalEstoque("Cnpj", 0) Then GoTo GoSToSave
                  If Not FLocalEstoque("InscricaoEstadual", 0) Then GoTo GoSToSave
                  If Not FLocalEstoque("Nome", 0) Then GoTo GoSToSave
                  If Not FLocalEstoque("Fantasia", 0) Then GoTo GoSToSave
                  If Not FLocalEstoque("Estado", 0) Then GoTo GoSToSave

                  S_Message "Gravando..."
                           With rstLocalEstoque
                                If Trim(txtIDLocalEstoque.Text) = vbNullString Or txtIDLocalEstoque.Text = "0" Then
                                   'Proximo código
                                   If .RecordCount > 0 Then
                                      .MoveLast
                                      txtCodigo.Text = !ID_LocalEstoque + 1
                                   Else
                                      txtCodigo.Text = 1
                                   End If
                                  .AddNew
                                Else
                                   If .RecordCount > 0 Then .MoveFirst
                                      .Find "ID_LocalEstoque=" & txtIDLocalEstoque.Text
                                      If Not .EOF Then
                                        If MsgBox("Local de Estoque já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                      Else
                                         .AddNew
                                      End If
                                   End If

                                   'aba 0
                                   !ID_Empresa = EmpresaID
                                   !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                                   !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                                   !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                                   !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                                   !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                                   !Cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                                   !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                                   !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                                   !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                                   !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                                   !Cidade = IIf(txtCidade.Text = vbNullString, Null, txtCidade.Text)
                                   !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                                   !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                                   If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                                   .Update
                                   txtIDLocalEstoque.Text = !ID_LocalEstoque
                                   Rem ***

                                   If Not argFlag Then
                                      SPosicionamento
                                   Else
                                      SSTabLocalEstoque.Tab = AbaAtual
                                   End If
                              End With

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
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                            If TypeOf Controles Is Combo Then Controles.ID = 0
                        Next
                        MasCep.Text = cMaskCepText
                        MaskDescricao.Text = cMaskPhoneText
                        
                        Me.Caption = VersaoWin
                        S_ShotCutKeyBaseboard rstLocalEstoque.AbsolutePosition, rstLocalEstoque.RecordCount, Me
                        SSTabLocalEstoque.Tab = 0
                        txtCodigo.SetFocus

        S_LockButton Me, False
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
              On Error GoTo 0
           Else
               On Error GoTo errGoSToLoad
           End If

        SToNew

        With rstLocalEstoque
                If .BOF Or .EOF Then
                   S_ErroBox "Não existe cliente cadastrados...", _
                             "Utilize a opção incluir para cadastro LocalEstoque.", _
                             "Navegação em Arquivo..."
                   GoTo GoSToLoad
                End If

                S_Message "Carregando do informação do banco de dados..."
                            txtIDLocalEstoque.Text = !ID_LocalEstoque
                            If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                            If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                            If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                            If Not IsNull(!Nome) Then txtNome.Text = !Nome
                            If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                            If Not IsNull(!Cep) Then MasCep.Text = !Cep
                            If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                            If Not IsNull(!numero) Then txtNro.Text = !numero
                            If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                            If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                            If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                            If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                            If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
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

Private Sub SToNewEmail()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                  txtDestinatario.Text = vbNullString
                  txtEmail.Text = vbNullString
                  txtHomePage.Text = vbNullString
                  
                  txtDestinatario.SetFocus
                  S_ShotCutKeyBaseboard rstLocalEstoqueEmails.AbsolutePosition, rstLocalEstoqueEmails.RecordCount, Me
        
                  S_LockButton Me, False
                        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNewEmail", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToNewContato()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                  ComboTipoContato.ID = 0
                  MaskDescricao.Mask = vbNullString
                  MaskDescricao.Text = vbNullString
                  txtNomeContato.Text = vbNullString
                  txtObservacaoContato.Text = vbNullString
                  
                  ComboTipoContato.SetFocus
                  S_ShotCutKeyBaseboard rstLocalEstoqueContatos.AbsolutePosition, rstLocalEstoqueContatos.RecordCount, Me
        
                  S_LockButton Me, False
                        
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

Private Sub SToLoadContato()
           If IniToEnvironmentTratamentoDeErros Then
              On Error GoTo 0
           Else
               On Error GoTo errGoSToLoad
           End If

        SToNewContato
                    
        With rstLocalEstoqueContatos
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDContato.Text = !ID_Contatos
                        If Not IsNull(!ID_TipoContato) Then ComboTipoContato.ID = !ID_TipoContato
                        If Not IsNull(!Descricao) Then
                           MaskDescricao.Text = !Descricao
                           MaskDescricao.Mask = ComboTipoContato.Column(2)
                        End If
                        If Not IsNull(!Contato) Then txtNomeContato.Text = !Contato
                        If Not IsNull(!Observacao) Then txtObservacaoContato.Text = !Observacao
               ComboTipoContato.SetFocus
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

Private Sub SToLoadEmail()
        If IniToEnvironmentTratamentoDeErros Then
              On Error GoTo 0
        Else
               On Error GoTo errGoSToLoad
        End If

        SToNewContato
                    
        With rstLocalEstoqueEmails
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDEmail.Text = !ID_Email
                        If Not IsNull(!Contato) Then txtDestinatario.Text = !Contato
                        If Not IsNull(!Email) Then txtEmail.Text = !Email
                        If Not IsNull(!Homepage) Then txtHomePage.Text = !Homepage
               txtDestinatario.SetFocus
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoadEmail", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSaveEmail()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim IDEmpresa As Integer
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FLocalEstoque("Destinatario", 2) Then GoTo GoSToSave
                If Not FLocalEstoque("Email", 2) Then GoTo GoSToSave
                        
        S_Message "Gravando..."
                With rstLocalEstoqueEmails
                     If Trim(txtIDLocalEstoque.Text) = vbNullString Or txtIDLocalEstoque.Text = "0" Then
                        SToSave True
                     End If
                     If Trim(txtIDEmail.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Email=" & txtIDEmail.Text
                        If Not .EOF Then
                           If MsgBox("Deseja altera-lo ?", _
                                     vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                     "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                              .AddNew
                           End If
                         End If
                        
                         'aba 0
                         !ID_Empresa = EmpresaID
                         !ID_LocalEstoque = txtIDLocalEstoque.Text
                         !Contato = IIf(Trim(txtDestinatario.Text) = vbNullString, Null, txtDestinatario.Text)
                         !Email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                         !Homepage = IIf(Trim(txtHomePage.Text) = vbNullString, Null, txtHomePage.Text)
                         If IsNull(!DataCadastro) Then !DataCadastro = Date
                         .Update
                         Rem ***
                         
                          SListViewGradeEmail
                          txtDestinatario.SetFocus
                End With
                        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSaveEmail", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSaveContato()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim IDEmpresa As Integer
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FLocalEstoque("Tipo", 1) Then GoTo GoSToSave
                        
        S_Message "Gravando..."
                With rstLocalEstoqueContatos
                     If Trim(txtIDLocalEstoque.Text) = vbNullString Or txtIDLocalEstoque.Text = "0" Then
                        SToSave True
                     End If
                     If Trim(txtIDContato.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Contatos=" & txtIDContato.Text
                        If Not .EOF Then
                           If MsgBox("Deseja altera-lo ?", _
                                     vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                     "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                              .AddNew
                           End If
                         End If
                        
                         'aba 0
                         !ID_Empresa = EmpresaID
                         !ID_LocalEstoque = txtIDLocalEstoque.Text
                         !ID_TipoContato = ComboTipoContato.ID
                         !Descricao = IIf(Trim(MaskDescricao.Text) = vbNullString, Null, MaskDescricao.Text)
                         !Contato = IIf(Trim(txtNomeContato.Text) = vbNullString, Null, txtNomeContato.Text)
                         !Observacao = IIf(Trim(txtObservacaoContato.Text) = vbNullString, Null, txtObservacaoContato.Text)
                         If IsNull(!DataCadastro) Then !DataCadastro = Date
                         .Update
                         Rem ***
                         
                          SListViewGradeContato
                End With
                        
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSaveContato", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToExcludeContato()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        Dim Flag As Boolean
        
        If Trim(txtIDContato.Text) = vbNullString Then
           S_ErroBox "Sem Contato ativo...", _
                     "Para poder excluir é necessário que o Contato esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSTExclude
        End If
                    
        If MsgBox("Deseja realmente Excluir este Contato ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_ProdutoLocalEstoqueContatos", txtIDContato.Text, "Contatos") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SListViewGradeContato
                     SToNewContato
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
 
GoSTExclude:
            S_EndOFMessage
            Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExcludeContato", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit:: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToExcludeEmail()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        Dim Flag As Boolean
        
        If Trim(txtIDEmail.Text) = vbNullString Then
           S_ErroBox "Sem e-Mail ativo...", _
                     "Para poder excluir é necessário que o e-Mail esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSTExclude
        End If
                    
        If MsgBox("Deseja realmente Excluir este e-Mail ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_ProdutorstLocalEstoqueEmails", txtIDEmail.Text, "Email") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SListViewGradeEmail
                     SToNewEmail
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
 
GoSTExclude:
            S_EndOFMessage
            Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExcludeContato", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub ComboTipoContato_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboTipoContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If ComboTipoContato.ID > 0 Then
              labEmpresa(11).Caption = ComboTipoContato.Text
              With MaskDescricao
                   .Mask = vbNullString
                   .Mask = ComboTipoContato.Column(2)
                   .SetFocus
              End With
           End If
        End If
End Sub

Private Sub CommandButtonContatos_Click()
        txtNomeContato.Text = txtNome.Text
        txtObservacaoContato.SetFocus
End Sub

Private Sub CommandButtonRodape_Click(Index As Integer)
        With SSTabLocalEstoque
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
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "Vendas_ProdutoLocalEstoque|ID_Cliente/Fantasia/Nome|ID_Cliente/Fantasiap/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ID"
                    Case 2
                        .PassVarWhoParameters = "SystemTabela_Bairro|ID_Bairro/Bairro|ID_Bairro/Bairro|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtBairro"
                    Case 3
                        .PassVarWhoParameters = "SystemTabela_Cidade|ID_Cidade/Cidade|ID_Cidade/Cidade|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtCidade"
                    Case 4
                        .PassVarWhoParameters = "SystemTabela_Estado|ID_Estado/Sigla/Estado|ID_Estado/Sigla/Estado|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtEstado"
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
        With SSTabLocalEstoque
            Select Case KeyCode
                   Case vbKeyF3
                        If Shift = 1 Then
                           CommandButtonContatos.Value = True
                        Else
                           SToKeyPress
                        End If
                   Case vbKeyF4: SToReport
                   Case vbKeyF5
                        If Shift = 1 Then
                           SToSearchNumber
                        Else
                           SToSearch
                        End If
                   Case vbKeyF6
                        Select Case SSTabLocalEstoque.Tab
                               Case 0: SToExclude
                               Case 1: SToExcludeContato
                               Case 2: SToExcludeEmail
                        End Select
                   Case vbKeyF7
                        Select Case SSTabLocalEstoque.Tab
                               Case 0: SToSave False
                               Case 1: SToSaveContato
                               Case 2: SToSaveEmail
                        End Select
                   Case vbKeyF8
                        Select Case SSTabLocalEstoque.Tab
                               Case 0: SToNew
                               Case 1: SToNewContato
                               Case 2: SToNewEmail
                        End Select
                   Case vbKeyF9: SToRubber
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                   Case vbKeyEscape: SToExit
                   Case vbKeyControl
                        If Shift = 1 Then
                            Let CountControl = CountControl + 1
                            Select Case CountControl
                                   Case 0
                                        Select Case .Tab
                                               Case 1: ComboTipoContato.SetFocus
                                               Case 2: txtDestinatario.SetFocus
                                        End Select
                                   Case 1
                                        Select Case .Tab
                                               Case 1: ListViewContatos.SetFocus
                                               Case 2: ListViewEmail.SetFocus
                                        End Select
                                   Case Else
                                        Let CountControl = 0
                                        Select Case .Tab
                                               Case 1: ComboTipoContato.SetFocus
                                               Case 2: txtDestinatario.SetFocus
                                        End Select
                            End Select
                        Else
                            .Tab = Choose(.Tab + 1, 1, 2, 0)
                        End If
            End Select
        End With
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela de LocalEstoque..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Cadastro de Local de Estoque", "Local de Estoque", True, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_ProdutosLocalEstoque") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_ProdutosLocalEstoqueContatos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_ProdutosLocalEstoqueEmails") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Cep") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Bairro") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Cidade") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SystemTabela_Estado") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewCliente = "Select * " & _
                                       "From Vendas_ProdutosLocalEstoque " & _
                                       "Where (((Vendas_ProdutosLocalEstoque.FlagExclusao)=False) and ((Vendas_ProdutosLocalEstoque.ID_Empresa)=" & EmpresaID & "))"

                  Let SqlViewClienteContato = "Select * " & _
                                              "From Vendas_ProdutosLocalEstoqueContatos " & _
                                              "Where (((Vendas_ProdutosLocalEstoqueContatos.FlagExclusao)=False) and ((Vendas_ProdutosLocalEstoqueContatos.ID_Empresa)=" & EmpresaID & "))" & _
                                              "Order By Vendas_ProdutosLocalEstoqueContatos.Contato"

                  Let SqlViewClienteEmail = "Select * " & _
                                            "From Vendas_ProdutosLocalEstoqueEmails " & _
                                            "Where (((Vendas_ProdutosLocalEstoqueEmails.FlagExclusao)=False)  and ((Vendas_ProdutosLocalEstoqueEmails.ID_Empresa)=" & EmpresaID & "))" & _
                                            "Order By Vendas_ProdutosLocalEstoqueEmails.Contato"
                                            
        S_Message "Abrindo o arquivo de LocalEstoque..."
                  Set rstLocalEstoque = CreateObject("ADODB.RecordSet")
                  Set rstLocalEstoque.ActiveConnection = CnnConexao
                  rstLocalEstoque.Open SqlViewCliente, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Contatos da LocalEstoque..."
                  Set rstLocalEstoqueContatos = CreateObject("ADODB.RecordSet")
                  Set rstLocalEstoqueContatos.ActiveConnection = CnnConexao
                  rstLocalEstoqueContatos.Open SqlViewClienteContato, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de e-Mails da LocalEstoque..."
                  Set rstLocalEstoqueEmails = CreateObject("ADODB.RecordSet")
                  Set rstLocalEstoqueEmails.ActiveConnection = CnnConexao
                  rstLocalEstoqueEmails.Open SqlViewClienteEmail, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstLocalEstoque.AbsolutePosition, rstLocalEstoque.RecordCount, Me
                  SSTabLocalEstoque.Tab = 0
                  SCloseAbas False

        S_Message "Carregar combos"
                  SCombos

        S_Message "Lista de contatos e e-Mail - Cria o cabecalho..."
                  With ListViewContatos
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Tipo", 1300, lvwColumnLeft
                       .ColumnHeaders.Add , , "Telefone", 1900, lvwColumnRight
                       .ColumnHeaders.Add , , "Nome do Contato", 3000, lvwColumnLeft
                       .ColumnHeaders.Add , , "Observação", 2800, lvwColumnLeft
                  End With

                  With ListViewEmail
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Nome do Contato", 2500, lvwColumnLeft
                       .ColumnHeaders.Add , , "e-Mail", 3200, lvwColumnLeft
                       .ColumnHeaders.Add , , "Home Page", 3200, lvwColumnLeft
                  End With
                  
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
        rstLocalEstoque.Close
        Set rstLocalEstoque = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub LabelCep_Click()
        With ToolsCep
             .PassVarWhoParameters = F_OnlyNumbers(MasCep.Text) & "%"
             .PassVarWhoFormulario = Me.Name
             .PassVarWhoAdress = "normal"
             .Show
        End With
End Sub

Private Sub ListViewContatos_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewContatos, ColumnHeader.Index - 1
End Sub

Private Sub ListViewContatos_DblClick()
        SViewContato
End Sub

Private Sub ListViewContatos_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewContato
End Sub

Private Sub ListViewEmail_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewContatos, ColumnHeader.Index - 1
End Sub

Private Sub ListViewEmail_DblClick()
        SViewEmail
End Sub

Private Sub ListViewEmail_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewEmail
End Sub

Private Sub MasCep_Change()
        S_LockButton Me, True
End Sub

Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Cep", SSTabLocalEstoque.Tab) Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub

Private Sub MaskDescricao_Change()
        S_LockButton Me, True
End Sub

Private Sub MaskDescricao_GotFocus()
        With MaskDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MaskDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtNomeContato.SetFocus
        End If
End Sub

Private Sub MaskDescricao_LostFocus()
        MaskDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        With SSTabLocalEstoque
            Select Case Index
                   Case 10: SToExit
                   Case 9: SToRubber
                   Case 8
                        Select Case .Tab
                               Case 0: SToNew
                               Case 1: SToNewContato
                               Case 2: SToNewEmail
                        End Select
                   Case 7
                        Select Case .Tab
                               Case 0: SToSave False
                               Case 1: SToSaveContato
                               Case 2: SToSaveEmail
                        End Select
                   Case 6
                        Select Case .Tab
                               Case 0: SToExclude
                               Case 1: SToExcludeContato
                               Case 2: SToExcludeEmail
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

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub SSTabLocalEstoque_Click(PreviousTab As Integer)
        Select Case SSTabLocalEstoque.Tab
               Case 0
                    mctopbannerTela.BannerCaption = "Cadastro de Local de Estoque"
                    txtCodigo.SetFocus
               Case 1
                    mctopbannerTela.BannerCaption = "Cadastro de Contatos no Local de Estoque"
                    ComboTipoContato.SetFocus
                    SListViewGradeContato
               Case 2
                    mctopbannerTela.BannerCaption = "Cadastro de e-Mails no Local de Estoque"
                    txtDestinatario.SetFocus
                    SListViewGradeEmail
        End Select

        S_EndOFMessage
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Cliente..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   If rstLocalEstoque.RecordCount > 0 Then rstLocalEstoque.MoveFirst
                   rstLocalEstoque.Find "ID_LocalEstoque=" & txtAutomatico.Text
                   If Not rstLocalEstoque.EOF Then SToLoad
                End If
                
        S_EndOFMessage
End Sub

Private Sub txtBairro_Change()
        S_LockButton Me, True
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

Private Sub txtCidade_Change()
        S_LockButton Me, True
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

Private Sub txtCnpj_Change()
        S_LockButton Me, True
End Sub

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Cnpj", SSTabLocalEstoque.Tab) Then
              With rstLocalEstoque
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "Cnpj=" & txtCnpj.Text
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

Private Sub TxtCodigo_Change()
        S_LockButton Me, True
End Sub

Private Sub txtCodigo_GotFocus()
        With txtCodigo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           S_Message "Procurando pelo código..."
                    With rstLocalEstoque
                         If .RecordCount > 0 Then .MoveFirst
                         .Find "Codigo='" & txtCodigo.Text & "'"
                         If Not .EOF Then SToLoad
                    End With
            S_EndOFMessage
            txtCnpj.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplemento_Change()
        S_LockButton Me, True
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

Private Sub txtDestinatario_Change()
        S_LockButton Me, True
End Sub

Private Sub txtDestinatario_GotFocus()
        With txtDestinatario
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDestinatario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Destinatario", 2) Then txtEmail.SetFocus
        End If
End Sub

Private Sub txtDestinatario_LostFocus()
        txtDestinatario.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_Change()
        S_LockButton Me, True
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Email", 2) Then txtHomePage.SetFocus
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_Change()
        S_LockButton Me, True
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

Private Sub txtEstado_Change()
        S_LockButton Me, True
End Sub

Private Sub txtEstado_GotFocus()
        txtEstado.SelLength = txtEstado.MaxLength
        txtEstado.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Estado", SSTabLocalEstoque.Tab) Then txtObservacao.SetFocus
        End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_Change()
        S_LockButton Me, True
End Sub

Private Sub txtFantasia_GotFocus()
        txtFantasia.SelLength = txtFantasia.MaxLength
        txtFantasia.BackColor = IniColorGoFocus
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Fantasia", SSTabLocalEstoque.Tab) Then
              If Trim(txtIDLocalEstoque.Text) = vbNullString Then
                 S_Message "Procurando pelo Apelido..."
                          With rstLocalEstoque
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
              MasCep.SetFocus
           End If
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtHomePage_Change()
        S_LockButton Me, True
End Sub

Private Sub txtHomePage_GotFocus()
        txtHomePage.SelLength = txtHomePage.MaxLength
        txtHomePage.BackColor = IniColorGoFocus
End Sub

Private Sub txtHomePage_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSaveEmail
        End If
End Sub

Private Sub txtHomePage_LostFocus()
        txtHomePage.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDLocalEstoque_Change()
        SCloseAbas (Trim(txtIDLocalEstoque.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_Change()
        S_LockButton Me, True
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("InscricaoEstadual", SSTabLocalEstoque.Tab) Then txtNome.SetFocus
        End If
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " " & txtNome.Text
        S_LockButton Me, True
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FLocalEstoque("Nome", SSTabLocalEstoque.Tab) Then
              If Trim(txtIDLocalEstoque.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstLocalEstoque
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
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
End Sub

Private Sub txtNomeContato_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNomeContato_GotFocus()
        With txtNomeContato
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNomeContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtObservacaoContato.SetFocus
        End If
End Sub

Private Sub txtNomeContato_LostFocus()
        txtNomeContato.BackColor = IniColorLostFocus
End Sub

Private Sub txtNro_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNro_GotFocus()
        txtNro.SelLength = txtNro.MaxLength
        txtNro.BackColor = IniColorGoFocus
End Sub

Private Sub txtNro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComplemento.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNro_LostFocus()
        txtNro.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_Change()
        S_LockButton Me, True
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabLocalEstoque.Tab = SSTabLocalEstoque.Tab + 1
           ComboTipoContato.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoContato_Change()
        S_LockButton Me, True
End Sub

Private Sub txtObservacaoContato_GotFocus()
        With txtObservacaoContato
             .SelLength = .MaxLength
             .BackColor = IniColorLostFocus
        End With
End Sub

Private Sub txtObservacaoContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSaveContato
        End If
End Sub

Private Sub txtObservacaoContato_LostFocus()
        txtObservacaoContato.BackColor = IniColorLostFocus
End Sub
