VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form Cadastro_Fornecedor 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Fornecedores"
   ClientHeight    =   7725
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12030
   ForeColor       =   &H00808000&
   Icon            =   "Financeiro_Fornecedores.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   12030
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   7
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   8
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
         Picture         =   "Financeiro_Fornecedores.frx":08CA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   720
         TabIndex        =   9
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
         Picture         =   "Financeiro_Fornecedores.frx":151C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   -120
         TabIndex        =   10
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
         Picture         =   "Financeiro_Fornecedores.frx":216E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   11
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
         Picture         =   "Financeiro_Fornecedores.frx":3E78
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   12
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
         Picture         =   "Financeiro_Fornecedores.frx":4CCA
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   13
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
         Picture         =   "Financeiro_Fornecedores.frx":4FE4
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   14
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
         Picture         =   "Financeiro_Fornecedores.frx":5436
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   15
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
         Picture         =   "Financeiro_Fornecedores.frx":5D18
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   16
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
         Picture         =   "Financeiro_Fornecedores.frx":616A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   17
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
         Picture         =   "Financeiro_Fornecedores.frx":6DBC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   0
         TabIndex        =   18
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
         Picture         =   "Financeiro_Fornecedores.frx":7A0E
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   120
      ScaleHeight     =   255
      ScaleWidth      =   7695
      TabIndex        =   0
      Top             =   7320
      Width           =   7695
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F4_Relatórios"
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   6
         ToolTipText     =   "Abre as opçõe de relatórios."
         Top             =   0
         Width           =   975
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   5
         Left            =   0
         Picture         =   "Financeiro_Fornecedores.frx":7B6D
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
         TabIndex        =   5
         ToolTipText     =   "Abre a janela de pesquisa."
         Top             =   0
         Width           =   915
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   6
         Left            =   1380
         Picture         =   "Financeiro_Fornecedores.frx":D77F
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
         TabIndex        =   4
         ToolTipText     =   "Exclui um Lançamento."
         Top             =   0
         Width           =   735
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   7
         Left            =   2820
         Picture         =   "Financeiro_Fornecedores.frx":E5C1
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
         TabIndex        =   3
         ToolTipText     =   "Grava ou Altera um lançamento."
         Top             =   0
         Width           =   750
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   0
         Left            =   4020
         Picture         =   "Financeiro_Fornecedores.frx":106EB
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
         TabIndex        =   2
         ToolTipText     =   "Limpa as campos para um novo lançamento."
         Top             =   0
         Width           =   660
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   9
         Left            =   5220
         Picture         =   "Financeiro_Fornecedores.frx":10B2D
         Stretch         =   -1  'True
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Esc_Sair"
         Height          =   195
         Index           =   11
         Left            =   6660
         TabIndex        =   1
         ToolTipText     =   "Encerra a janela de lançamento."
         Top             =   0
         Width           =   630
      End
   End
   Begin TabDlg.SSTab SSTabFornecedores 
      Height          =   6135
      Left            =   30
      TabIndex        =   19
      Top             =   960
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10821
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BackColor       =   16777215
      ForeColor       =   8388608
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
      TabPicture(0)   =   "Financeiro_Fornecedores.frx":16DC3
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameRepresentante(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Compras"
      TabPicture(1)   =   "Financeiro_Fornecedores.frx":16DDF
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameEmpresas(0)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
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
         Height          =   5535
         Index           =   0
         Left            =   -74880
         TabIndex        =   68
         Top             =   45
         Width           =   10215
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
            TabIndex        =   69
            Top             =   1080
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSComctlLib.ListView ListView1 
            Height          =   4815
            Left            =   120
            TabIndex        =   70
            Top             =   600
            Width           =   9855
            _ExtentX        =   17383
            _ExtentY        =   8493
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
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   0
            Left            =   10680
            Picture         =   "Financeiro_Fornecedores.frx":16DFB
            Top             =   480
            Width           =   480
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Últimas Compras:"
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
            Left            =   120
            TabIndex        =   71
            Top             =   240
            Width           =   1710
         End
      End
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
         Height          =   5655
         Index           =   0
         Left            =   120
         TabIndex        =   20
         Top             =   30
         Width           =   10215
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
            Left            =   480
            Locked          =   -1  'True
            TabIndex        =   72
            Top             =   5280
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtObservacaoContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6480
            MaxLength       =   20
            TabIndex        =   60
            Top             =   4200
            Width           =   3615
         End
         Begin VB.TextBox txtNomeContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3480
            MaxLength       =   20
            TabIndex        =   59
            Top             =   4200
            Width           =   2655
         End
         Begin VB.CommandButton CommandButtonContatos 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Left            =   6120
            Picture         =   "Financeiro_Fornecedores.frx":17105
            Style           =   1  'Graphical
            TabIndex        =   58
            Top             =   4200
            Width           =   375
         End
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   40
            Top             =   2160
            Width           =   6615
         End
         Begin VB.TextBox txtNome 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   39
            Top             =   360
            Width           =   7935
         End
         Begin VB.TextBox txtCnpj 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   38
            Top             =   1440
            Width           =   3015
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8640
            MaxLength       =   5
            TabIndex        =   37
            Top             =   2160
            Width           =   1095
         End
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   36
            Top             =   2520
            Width           =   6615
         End
         Begin VB.TextBox txtObservacao 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   35
            Top             =   3615
            Width           =   8295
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
            Left            =   0
            Locked          =   -1  'True
            TabIndex        =   34
            Top             =   3000
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   1
            Left            =   9360
            Picture         =   "Financeiro_Fornecedores.frx":18DFF
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   360
            Visible         =   0   'False
            Width           =   375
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
            Left            =   600
            MaxLength       =   20
            TabIndex        =   32
            Top             =   4800
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtBairro 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   31
            Top             =   2880
            Width           =   2175
         End
         Begin VB.TextBox txtCidade 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   30
            Top             =   2880
            Width           =   2295
         End
         Begin VB.TextBox txtEstado 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   2
            TabIndex        =   29
            Top             =   2880
            Width           =   1095
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   3
            Left            =   7080
            Picture         =   "Financeiro_Fornecedores.frx":1AAF9
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   4
            Left            =   9360
            Picture         =   "Financeiro_Fornecedores.frx":1C7F3
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   2880
            Width           =   375
         End
         Begin VB.TextBox txtInscricaoEstadual 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   5280
            MaxLength       =   20
            TabIndex        =   26
            Top             =   1440
            Width           =   2295
         End
         Begin VB.TextBox txtFantasia 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   25
            Top             =   720
            Width           =   6615
         End
         Begin VB.TextBox txtEmail 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   24
            Top             =   3240
            Width           =   8295
         End
         Begin VB.TextBox txtPathFoto 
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
            Left            =   8640
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   1320
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.TextBox txtAtividade 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   22
            Top             =   1080
            Width           =   6615
         End
         Begin VB.PictureBox PictureBg 
            BackColor       =   &H0000FF00&
            Height          =   255
            Left            =   0
            ScaleHeight     =   195
            ScaleWidth      =   795
            TabIndex        =   21
            Top             =   0
            Visible         =   0   'False
            Width           =   855
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1440
            TabIndex        =   41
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "#####-###"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskDescricao 
            Height          =   300
            Left            =   1560
            TabIndex        =   61
            Top             =   4200
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   529
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSComctlLib.ListView ListViewContatos 
            Height          =   855
            Left            =   240
            TabIndex        =   62
            Top             =   4560
            Width           =   9855
            _ExtentX        =   17383
            _ExtentY        =   1508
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
            Appearance      =   1
            NumItems        =   0
         End
         Begin SimpleCombo.Combo ComboTipoContato 
            Height          =   315
            Left            =   240
            TabIndex        =   63
            Top             =   4200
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
            Left            =   6480
            TabIndex        =   67
            Top             =   3960
            Width           =   1260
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
            Left            =   3480
            TabIndex        =   66
            Top             =   3960
            Width           =   1815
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
            Left            =   1560
            TabIndex        =   65
            Top             =   3960
            Width           =   1050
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
            Left            =   240
            TabIndex        =   64
            Top             =   3960
            Width           =   510
         End
         Begin VB.Image imaRepresentante 
            Height          =   480
            Index           =   0
            Left            =   80
            Picture         =   "Financeiro_Fornecedores.frx":1E4ED
            Top             =   240
            Width           =   480
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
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
            Left            =   720
            TabIndex        =   55
            ToolTipText     =   "Nome completo do cliente"
            Top             =   360
            Width           =   690
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Endereço:"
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
            Left            =   480
            TabIndex        =   54
            ToolTipText     =   "Endereço completo do cliente..."
            Top             =   2160
            Width           =   930
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro:"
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
            Index           =   9
            Left            =   825
            TabIndex        =   53
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2880
            Width           =   585
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cep:"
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
            Left            =   960
            TabIndex        =   52
            ToolTipText     =   "Código de endereçamento postal..."
            Top             =   1800
            Width           =   420
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CNPJ / CPF:"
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
            Left            =   240
            TabIndex        =   51
            ToolTipText     =   "Código Nacional de pessoas Juridica..."
            Top             =   1440
            Width           =   1110
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Estado:"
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
            Index           =   7
            Left            =   7560
            TabIndex        =   50
            ToolTipText     =   "Estado onde se localiza o cliente..."
            Top             =   2880
            Width           =   690
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cidade:"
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
            Left            =   4080
            TabIndex        =   49
            ToolTipText     =   "Cidade onde se localiza o cliente..."
            Top             =   2880
            Width           =   705
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nro:"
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
            Index           =   5
            Left            =   8160
            TabIndex        =   48
            ToolTipText     =   "Numero do endereço do cliente..."
            Top             =   2160
            Width           =   375
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Complemento:"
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
            Index           =   6
            Left            =   105
            TabIndex        =   47
            ToolTipText     =   "Complemento do endereço (Ex: Apt, Bloco, andar etc...)"
            Top             =   2520
            Width           =   1305
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            Caption         =   "Observação:"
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
            Index           =   10
            Left            =   240
            TabIndex        =   46
            ToolTipText     =   "Observações gerais..."
            Top             =   3600
            Width           =   1170
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "IE / RG:"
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
            Index           =   31
            Left            =   4560
            TabIndex        =   45
            ToolTipText     =   "Inscrição Estatual..."
            Top             =   1440
            Width           =   675
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Apelido:"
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
            Index           =   32
            Left            =   525
            TabIndex        =   44
            ToolTipText     =   "Nome fantasia ou um apelido na qual se refere ao cliente..."
            Top             =   720
            Width           =   885
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "e-mail:"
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
            Index           =   14
            Left            =   810
            TabIndex        =   43
            ToolTipText     =   "Nome completo do cliente"
            Top             =   3240
            Width           =   600
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Atividade:"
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
            Left            =   510
            TabIndex        =   42
            ToolTipText     =   "Nome fantasia ou um apelido na qual se refere ao cliente..."
            Top             =   1080
            Width           =   900
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Width           =   12030
      _ExtentX        =   21220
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
      Picture         =   "Financeiro_Fornecedores.frx":1E7F7
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10440
      TabIndex        =   57
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7200
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Financeiro_Fornecedores.frx":1E813
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   12000
      X2              =   0
      Y1              =   7200
      Y2              =   7200
   End
End
Attribute VB_Name = "Cadastro_Fornecedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer

Dim rstFornecedores As New ADODB.Recordset
Dim rstFornecedoresContato As New ADODB.Recordset
Dim rstContatos As New ADODB.Recordset

Dim SqlViewFornecedores As String
Dim SqlViewFornecedoresContato As String


Dim lResearchTables As Boolean
Dim FlagFornecedoresContato As Boolean

Dim InstrucaoFind As String
Dim LiFornecedoresID As ListItem
Dim LiContatosID As ListItem
Dim VersaoWin As String
Dim CountControl As Integer

Private Function F_UltimoFornecedor() As Long
        Dim Cmd As New ADODB.Command
        Dim rstUltimoCodigo As New ADODB.Recordset
        Set Cmd.ActiveConnection = CnnConexao
        Cmd.CommandText = "SPReturn_UltimoFornecedor"
        Set rstUltimoCodigo = Cmd.Execute(, EmpresaID, adCmdStoredProc)
        With rstUltimoCodigo
            If .RecordCount > 0 Then
                .MoveLast
                F_UltimoFornecedor = !ID_Fornecedor + 1
            Else
                F_UltimoFornecedor = 1
            End If
        End With
End Function

Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
End Sub

Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabFornecedores
            .TabEnabled(1) = argFlag
            .TabEnabled(2) = argFlag
        End With
        
        CommandButtonRodape(2).Enabled = argFlag
        CommandButtonRodape(3).Enabled = argFlag
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o código do Fornecedor.", "Busca pelo Código do Fornecedor.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstFornecedores
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_Fornecedor=" & Busca
                   If Not .EOF Then
                      SToLoad
                   Else
                      S_ErroBox "Nenhum Fornecedor foi encontrado com o código pedido.", _
                                "Refaça a busca ou chame o relatório e verifique se existe.", _
                                "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é código do Fornecedor.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub

Private Sub SViewContato()
        Dim Criterio As String
        
        With ListViewContatos
             Let Criterio = "ID_Contatos=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With
        
        With rstFornecedoresContato
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoadContato
        End With
End Sub

Private Sub SListViewGradeContato()
        With txtIDFornecedores
            If Trim(.Text) = vbNullString Then
               .Text = 0
            End If
        End With
        
        S_Message "Carregando Consulta..."
                  Dim Cmd As New ADODB.Command
                  Dim rstListViewContato As New ADODB.Recordset
           
                  Set Cmd.ActiveConnection = CnnConexao
                  Cmd.CommandText = "SPListView_CadastroFornecedoresContatos"
                  Set rstListViewContato = Cmd.Execute(, Array(EmpresaID, CDbl(txtIDFornecedores.Text)), adCmdStoredProc)
                  
        S_Message "Cria o cabecalho..."
                    With ListViewContatos
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Tipo", 1300, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 1940, lvwColumnLeft
                           .ColumnHeaders.Add , , "Nome do Contato", 3000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Observação", 3500, lvwColumnLeft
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

Private Sub SCombos()
        S_Message "Carregando combo..."
                  Dim rstComboContatos As New ADODB.Recordset
                  Dim SqlViewrstComboContatos As String
                  
                  Let SqlViewrstComboContatos = "SysTemTabelaCbo_TipoContato"
                  Set rstComboContatos = CreateObject("ADODB.RecordSet")
                  Set rstComboContatos.ActiveConnection = CnnConexao
                  rstComboContatos.Open SqlViewrstComboContatos, , adOpenForwardOnly, adLockReadOnly
                  With rstComboContatos
                       If .RecordCount > 0 Then .MoveFirst
                       ComboTipoContato.DataArray = .GetRows(.RecordCount)
                       ComboTipoContato.ID = 1
                       .Close
                       Set rstComboContatos = Nothing
                  End With
                  
        S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer
        
        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
           ' SendKeysA 34, True
        Next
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

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "mascep": butTable(0).Value = True
                   Case "txtnome": butTable(1).Value = True
                   Case "txtbairro": butTable(2).Value = True
                   Case "txtcidade": butTable(3).Value = True
                   Case "txtestado": butTable(4).Value = True
          End Select
End Sub

Private Function FFornecedores(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        SSTabFornecedores.Tab = aAba
        Select Case aField
               Case "Tipo"
                    If ComboTipoContato.ID = 0 Then
                       S_ErroBox "Informe o tipo", _
                                 "É necessário informar o tipo.", _
                                 "Validação do Tipo."
                       Flag = False
                    End If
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
                  Case "Tipo": ComboTipoContato.SetFocus
                  Case "Email": txtEmail.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
           End Select
        End If
        FFornecedores = Flag
End Function

Private Sub SToRubber()
        Let CountAll = 0
        Select Case SSTabFornecedores.Tab
               Case 0
                    txtCnpj.Text = vbNullString
                    txtInscricaoEstadual.Text = vbNullString
                    txtNome.Text = vbNullString
                    txtFantasia.Text = vbNullString
                    MasCep.Text = cMaskCepText
                    txtEndereco.Text = vbNullString
                    txtNro.Text = vbNullString
                    txtComplemento.Text = vbNullString
                    txtBairro.Text = vbNullString
                    txtCidade.Text = vbNullString
                    txtEstado.Text = vbNullString
                    txtEmail.Text = vbNullString
                    txtObservacao.Text = vbNullString
               Case 1
                    SToNewContato
        End Select
End Sub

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
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Cadastro_Fornecedor|ID_Fornecedor/Fantasia/Nome|ID_Fornecedor/Fantasia/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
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
                    
        If MsgBox("Deseja realmente Excluir este Contato?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_CadastroFornecedoresContatos", txtIDContato.Text, "Contatos") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SListViewGradeContato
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

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToExclude
        End If

        Dim Flag As Boolean
        
        If Trim(txtIDFornecedores.Text) = vbNullString Then
           S_ErroBox "Sem Fornecedor ativo...", _
                    "Para poder excluir é necessário que o Fornecedor esteja ativo em tela.", _
                    "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir este Fornecedor ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Cadastro_Fornecedor", txtIDFornecedores.Text, "Fornecedores") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
                        SOpenTable SqlViewFornecedores, True
                        SToNew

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

Private Sub SToSaveContato()
        If IniToEnvironmentTratamentoDeErros Then
        '   On Error GoTo 0
        Else
        '   On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo dos dados para gravação..."
                If Not FFornecedores("Tipo", 1) Then GoTo GoSToSave
                        
        S_Message "Gravando..."
                With rstFornecedoresContato
                     If Trim(txtIDFornecedores.Text) = vbNullString Or txtIDFornecedores.Text = "0" Then
                        SToSave True
                     End If
                     If Trim(txtIDContato.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Contatos=" & txtIDContato.Text
                        If Not .EOF Then
                           If MsgBox("Confirma Alteração ?", _
                                     vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                     "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                              .AddNew
                           End If
                         End If
                        
                         'aba 0
                         !ID_Empresa = EmpresaID
                         !ID_Fornecedor = CDbl(txtIDFornecedores.Text)
                         !ID_TipoContato = ComboTipoContato.ID
                         !Descricao = IIf(Trim(MaskDescricao.Text) = vbNullString, Null, MaskDescricao.Text)
                         !Contato = IIf(Trim(txtNomeContato.Text) = vbNullString, Null, txtNomeContato.Text)
                         !Observacao = IIf(Trim(txtObservacaoContato.Text) = vbNullString, Null, txtObservacaoContato.Text)
                         If IsNull(!DataCadastro) Then !DataCadastro = Date
                         .Update
                         Rem ***
                         
                         SToNewContato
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

Private Sub SToSave(argFlag As Boolean)
       
        'On Error GoTo errGoSToSave

        Dim IDFornecedores As Integer
        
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
                               If MsgBox("Fornecedor já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        
                        'aba 0
                        !ID_Empresa = EmpresaID
                        !Cnpj = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                        !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                        !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                        !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                        !RamoAtividade = IIf(Trim(txtAtividade.Text) = vbNullString, Null, txtAtividade.Text)
                        !CEP = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                        !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                        !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                        !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                        !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                        !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                        !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                        !Email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                            
                        If Trim(txtPathFoto.Text) <> vbNullString Then
                           On Error Resume Next
                           S_SalveImage !Foto, txtPathFoto.Text
                        End If

                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        Let IDFornecedores = !ID_Fornecedor
                        txtIDFornecedores.Text = !ID_Fornecedor
                        Rem ***
                        
                        If Not argFlag Then
                           SPosicionamento
                        End If
                        Rem ***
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

Private Sub SToNewContato()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                  txtIDContato.Text = vbNullString
                  ComboTipoContato.ID = 0
                  MaskDescricao.Mask = vbNullString
                  MaskDescricao.Text = vbNullString
                  txtNomeContato.Text = vbNullString
                  txtObservacaoContato.Text = vbNullString
                  
                  ComboTipoContato.SetFocus
                  S_ShotCutKeyBaseboard rstFornecedores.AbsolutePosition, rstFornecedores.RecordCount, Me
        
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

Private Sub SToNew()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                    Dim Controles As Control
                    For Each Controles In Me.Controls
                        If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                    Next
                    
                    MasCep.Text = cMaskCepText
        
        txtNome.SetFocus
        S_ShotCutKeyBaseboard rstFornecedores.AbsolutePosition, rstFornecedores.RecordCount, Me
        SSTabFornecedores.Tab = 0
        
        S_LockButton Me, False
        txtNome.SetFocus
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
                    
        With rstFornecedoresContato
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

Private Sub SToLoad()
         
        'On Error GoTo errGoSToLoad

        SToNew
                    
        With rstFornecedores
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Banco de Dados de Fornecedores está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                S_Message "Carregando do informação do banco de dados..."
                                txtIDFornecedores.Text = rstFornecedores!ID_Fornecedor
                                If Not IsNull(!Cnpj) Then txtCnpj.Text = !Cnpj
                                If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                                If Not IsNull(!Nome) Then txtNome.Text = !Nome
                                If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                                If Not IsNull(!RamoAtividade) Then txtAtividade.Text = !RamoAtividade
                                If Not IsNull(!CEP) Then MasCep.Text = !CEP
                                If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                                If Not IsNull(!numero) Then txtNro.Text = !numero
                                If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                                If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                                If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                                If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                                If Not IsNull(!Email) Then txtEmail.Text = !Email
                                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                                
                                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        txtNome.SetFocus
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

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "SystemTabela_Cep|ID_Cep/CodigoPostal/Endereco|ID_Cep/Cep/Endereco|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "MasCep"
                    Case 1
                        '.PassVarWhoParameters = "Cadastro_Fornecedor|ID_Fornecedor/Codigo/Nome/Fantasia|ID_Fornecedor/Código/Nome/Fantasia|1|2"
                        .PassVarWhoParameters = "Cadastro_Fornecedor|ID_Fornecedor/Nome/Fantasia|ID_Fornecedor/Nome/Fantasia|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtNome"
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
End Sub

Private Sub ComboTipoContato_GotFocus()
         ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboTipoContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Tipo", 1) Then
              If ComboTipoContato.ID > 0 Then
                 labEmpresa(11).Caption = ComboTipoContato.Text
                 With MaskDescricao
                      .Mask = vbNullString
                      .Mask = ComboTipoContato.Column(2)
                      .SetFocus
                 End With
              End If
           End If
        End If
End Sub

Private Sub CommandButtonContatos_Click()
        txtNomeContato.Text = txtNome.Text
        txtObservacaoContato.SetFocus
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
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        With SSTabFornecedores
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
                        Select Case .Tab
                               Case 0: SToExclude
                               Case 1: SToExcludeContato
                        End Select
                   Case vbKeyF7
                        Select Case .Tab
                               Case 0: SToSave False
                               Case 1: SToSaveContato
                        End Select
                   Case vbKeyF8
                        Select Case .Tab
                               Case 0: SToNew
                               Case 1: SToNewContato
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
                                               Case 2: ComboTipoContato.SetFocus
                                        End Select
                                   Case 1
                                        Select Case .Tab
                                               Case 2: ListViewContatos.SetFocus
                                        End Select
                                   Case Else
                                        Let CountControl = 0
                                        Select Case .Tab
                                               Case 2: ComboTipoContato.SetFocus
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
          ' On Error GoTo errGoForm_Load
        End If
                  
        S_Message "Acionando Janela de Clientes..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Cadastro de Fornecedores.", "Fornecedor", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Fornecedor") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Cadastro_FornecedoresContatos") Then GoTo GoF_ResearchTables
                  
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewFornecedores = "Select * From Cadastro_Fornecedor " & _
                                             "Where (((Cadastro_Fornecedor.FlagExclusao)=False) and ((Cadastro_Fornecedor.ID_Empresa)=" & EmpresaID & "))" & _
                                             "Order By Cadastro_Fornecedor.Nome"
                                             
                  Let SqlViewFornecedoresContato = "Select * From Cadastro_FornecedoresContatos " & _
                                                    "Where ((Cadastro_FornecedoresContatos.FlagExclusao)=False) " & _
                                                    "Order By Cadastro_FornecedoresContatos.Contato"
                                          
        S_Message "Abrindo o arquivo de Empresas..."
                  Set rstFornecedores = CreateObject("ADODB.RecordSet")
                  Set rstFornecedores.ActiveConnection = CnnConexao
                  rstFornecedores.Open SqlViewFornecedores, , adOpenKeyset, adCmdTable
                  
                  Set rstFornecedoresContato = CreateObject("ADODB.RecordSet")
                  Set rstFornecedoresContato.ActiveConnection = CnnConexao
                  rstFornecedoresContato.Open SqlViewFornecedoresContato, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                  S_LockButton Me, False
                  SSTabFornecedores.Tab = 0
                  S_ShotCutKeyBaseboard rstFornecedores.AbsolutePosition, rstFornecedores.RecordCount, Me
        
        S_Message "Carregar combos"
                  SCombos
                  
        S_Message "Lista de contatos e e-Mail - Cria o cabeçalho..."
                  With ListViewContatos
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Tipo", 1300, lvwColumnLeft
                       .ColumnHeaders.Add , , "Telefone", 1900, lvwColumnCenter
                       .ColumnHeaders.Add , , "Nome do Contato", 3000, lvwColumnLeft
                       .ColumnHeaders.Add , , "Observação", 7000, lvwColumnLeft
                  End With
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        
        txtNome.SetFocus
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
        
        rstFornecedores.Close
        Set rstFornecedores = Nothing
        
        rstFornecedoresContato.Close
        Set rstFornecedoresContato = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
        
        HBSLoc.Menu_Empresas.Enabled = True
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

Private Sub MaskDescricao_Change()
        LockButton True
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
        
        With SSTabFornecedores
            Select Case Index
                   Case 10: SToExit
                   Case 9: SToRubber
                   Case 8
                        Select Case .Tab
                               Case 0: SToNew
                               Case 1: SToNewContato
                        End Select
                   Case 7
                        Select Case .Tab
                               Case 0: SToSave False
                               Case 1: SToSaveContato
                        End Select
                   Case 6
                        Select Case .Tab
                               Case 0: SToExclude
                               Case 1: SToExcludeContato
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

Private Sub SSTabFornecedores_Click(PreviousTab As Integer)
           Select Case SSTabFornecedores.Tab
                    Case 0
                         mctopbannerTela.BannerCaption = "Cadastro de Fornecedores"
                         txtNome.SetFocus
                    Case 1
                         mctopbannerTela.BannerCaption = "Contato do Fornecedores"
                         SListViewGradeContato
                         ComboTipoContato.SetFocus
           End Select
End Sub

Private Sub txtAtividade_Change()
        LockButton True
End Sub

Private Sub txtAtividade_GotFocus()
        With txtAtividade
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAtividade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCnpj.SetFocus
End Sub

Private Sub txtAtividade_LostFocus()
        txtAtividade.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Fornecedor..."
                    If Trim(txtAutomatico.Text) <> vbNullString Then
                        With rstFornecedores
                               If .RecordCount > 0 Then .MoveFirst
                               .Find "ID_Fornecedor=" & txtAutomatico.Text
                               If Not .EOF Then SToLoad
                        End With
                    End If
                    
        S_EndOFMessage
End Sub

Private Sub txtBairro_Change()
        LockButton True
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
        LockButton True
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
        LockButton True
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


Private Sub txtComplemento_Change()
        LockButton True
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

Private Sub txtEmail_Change()
        LockButton True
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
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_Change()
        LockButton True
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
        LockButton True
End Sub

Private Sub txtEstado_GotFocus()
        txtEstado.SelLength = txtEstado.MaxLength
        txtEstado.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Estado", SSTabFornecedores.Tab) Then txtEmail.SetFocus
       End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_Change()
        LockButton True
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
              txtAtividade.SetFocus
           End If
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDFornecedores_Change()
        SCloseAbas (Trim(txtIDFornecedores.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_Change()
        LockButton True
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
        LockButton True
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FFornecedores("Nome", SSTabFornecedores.Tab) Then
              If Trim(txtIDFornecedores.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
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
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
End Sub

Private Sub txtNomeContato_Change()
        LockButton True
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
        LockButton True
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
        If KeyAscii = vbKeyReturn Then
           SToSave True
           ComboTipoContato.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacaoContato_Change()
        LockButton True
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




