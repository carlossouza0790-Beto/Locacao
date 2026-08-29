VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Cadastro_GruposSubGrupo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Grupos e Sub-Grupos"
   ClientHeight    =   7980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12045
   Icon            =   "Vendas_Cadastro_GruposSubGrupo.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7980
   ScaleWidth      =   12045
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   24
      Top             =   1080
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   27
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":107B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   28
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   29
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1481
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   30
         ToolTipText     =   "Gravar ou Alterar um Grupo e SubGrupo"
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1668
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   31
         ToolTipText     =   "Incluir um novo Grupo e SubGrupo"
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":17F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   32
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   33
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   34
         ToolTipText     =   "Sair do cadastro de Grupos e SubGrupos"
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
         Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1D73
         BackColor       =   14215660
      End
   End
   Begin VB.Frame Frame1 
      Height          =   6135
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   10455
      Begin VB.PictureBox PictureCentroCusto 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         DrawStyle       =   1  'Dash
         ForeColor       =   &H80000008&
         Height          =   1335
         Left            =   1680
         ScaleHeight     =   1305
         ScaleWidth      =   6585
         TabIndex        =   19
         Top             =   2160
         Visible         =   0   'False
         Width           =   6615
         Begin mccommandv102.mcroundbutton mcroundbuttonCentroCusto 
            Height          =   615
            Index           =   0
            Left            =   120
            TabIndex        =   20
            ToolTipText     =   "Excluir o Grupo e seus SubGrupo"
            Top             =   480
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1085
            Caption         =   "Grupo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":1F67
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonCentroCusto 
            Height          =   615
            Index           =   1
            Left            =   2280
            TabIndex        =   21
            ToolTipText     =   "Excluir somente o SubGrupo"
            Top             =   480
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1085
            Caption         =   "SubGrupo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":2146
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonCentroCusto 
            Height          =   615
            Index           =   2
            Left            =   4440
            TabIndex        =   22
            ToolTipText     =   "Cancela a operação de excluir."
            Top             =   480
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1085
            Caption         =   "Cancelar"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":2325
            BackColor       =   14215660
         End
         Begin VB.Label LabelCentroCusto 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            Caption         =   "Escolha entre Grupo e SubGrupo para Exclusão."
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
            Height          =   375
            Left            =   240
            TabIndex        =   23
            Top             =   120
            Width           =   6135
         End
      End
      Begin VB.TextBox txtIDGrupo 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         DataField       =   "Descricao"
         DataSource      =   "datGrupo"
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
         MaxLength       =   40
         TabIndex        =   13
         Top             =   720
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Descricao"
         DataSource      =   "datGrupo"
         Height          =   300
         Left            =   720
         MaxLength       =   20
         TabIndex        =   12
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Descricao"
         DataSource      =   "datGrupo"
         Height          =   300
         Left            =   3000
         MaxLength       =   40
         TabIndex        =   11
         Top             =   480
         Width           =   7215
      End
      Begin VB.TextBox txtDescricaoSubGrupo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Descricao"
         DataSource      =   "datGrupo"
         Enabled         =   0   'False
         Height          =   300
         Left            =   3000
         MaxLength       =   40
         TabIndex        =   10
         Top             =   1080
         Width           =   7215
      End
      Begin VB.TextBox txtCodigoSubGrupo 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Descricao"
         DataSource      =   "datGrupo"
         Enabled         =   0   'False
         Height          =   300
         Left            =   720
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox txtIDSubGrupo 
         Height          =   285
         Left            =   0
         TabIndex        =   8
         Top             =   1080
         Visible         =   0   'False
         Width           =   630
      End
      Begin VB.TextBox txtAutomatico 
         Height          =   285
         Left            =   240
         TabIndex        =   7
         Top             =   600
         Visible         =   0   'False
         Width           =   630
      End
      Begin VB.OptionButton OptionCentroCusto 
         Caption         =   "Crédito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   0
         Left            =   7680
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton OptionCentroCusto 
         Caption         =   "Debito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   1
         Left            =   9000
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.Frame FrameCentroCusto 
         Caption         =   "Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   4575
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   1440
         Width           =   3255
         Begin MSComctlLib.ListView ListViewGrupo 
            Height          =   4095
            Left            =   120
            TabIndex        =   4
            Top             =   360
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   7223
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
            BorderStyle     =   1
            Appearance      =   0
            NumItems        =   0
         End
      End
      Begin VB.Frame FrameCentroCusto 
         Caption         =   "SubGrupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   4575
         Index           =   1
         Left            =   3480
         TabIndex        =   1
         Top             =   1440
         Width           =   6735
         Begin MSComctlLib.ListView ListViewSubGrupo 
            Height          =   4215
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   6495
            _ExtentX        =   11456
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
            BorderStyle     =   1
            Appearance      =   0
            NumItems        =   0
         End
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   0
         Left            =   720
         TabIndex        =   17
         Top             =   240
         Width           =   825
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição do Grupo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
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
         Left            =   3000
         TabIndex        =   16
         Top             =   240
         Width           =   1860
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição do SubGrupo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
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
         Left            =   3120
         TabIndex        =   15
         Top             =   840
         Width           =   2220
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código do SubGrupo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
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
         Left            =   720
         TabIndex        =   14
         Top             =   840
         Width           =   1950
      End
   End
   Begin MSComctlLib.ImageList imaTree 
      Left            =   0
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":250C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":256A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   12045
      _ExtentX        =   21246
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
      Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":25C8
   End
   Begin VB.PictureBox CommandButtonRodape 
      Height          =   495
      Index           =   0
      Left            =   9840
      ScaleHeight     =   435
      ScaleWidth      =   2115
      TabIndex        =   36
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   0
      Width           =   2175
   End
   Begin VB.PictureBox CommandButtonRodape 
      Height          =   495
      Index           =   1
      Left            =   9840
      ScaleHeight     =   435
      ScaleWidth      =   2115
      TabIndex        =   35
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   0
      Width           =   2175
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9960
      TabIndex        =   37
      Top             =   7320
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
      Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":25E4
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":27CD
      Top             =   7440
      Width           =   5700
   End
   Begin VB.Image Image3 
      Height          =   315
      Left            =   0
      Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":4A08
      Top             =   0
      Width           =   5700
   End
   Begin VB.Image Image2 
      Height          =   315
      Left            =   0
      Picture         =   "Vendas_Cadastro_GruposSubGrupo.frx":6C43
      Top             =   0
      Width           =   5700
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   12000
      Y1              =   7200
      Y2              =   7200
   End
End
Attribute VB_Name = "Cadastro_GruposSubGrupo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstGrupo As New ADODB.Recordset
Dim rstSubGrupo As New ADODB.Recordset
Dim rstConsulta As New ADODB.Recordset
Dim SqlViewGrupo As String
Dim SqlViewSubGrupo As String
Dim SqlViewConsulta As String
Dim lSave As Boolean
Dim pRecordCountActual
Dim Nos As Node
Dim xGrupo1 As String
Dim LiGrupoID As ListItem
Dim LiSubGrupoID As ListItem
Dim VersaoWin  As String

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "GRUP_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "GRUP_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "GRUP_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "GRUP_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "GRUP_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "GRUP_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "GRUP_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "GRUP_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "GRUP_NEW")

End Function
Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
        S_Senha
End Sub

Private Sub SFindGroupSubGroup(argItem As String, argGrupoAtivo As String)
        Dim sIDGrupo As Integer
        Let SqlView = "Codigo='" & argItem & "'"
        
        Select Case argGrupoAtivo
                Case "PrimeiroNivel"
                    If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
                    rstGrupo.Find SqlView
                    If Not rstGrupo.EOF Then SToLoad "Grupo"
                    If Not rstGrupo.EOF Then
                        Let SqlViewSubGrupo = "SELECT * From Cadastro_SubGrupos " & _
                                               "Where (((Cadastro_SubGrupos.ID_Grupo)=" & rstGrupo!ID_Grupo & _
                                               ") And ((Cadastro_SubGrupos.FlagExclusao) = False)) " & _
                                               "ORDER BY Cadastro_SubGrupos.Codigo"
                        rstSubGrupo.Close
                        Set rstSubGrupo = CreateObject("ADODB.Recordset")
                        Set rstSubGrupo.ActiveConnection = CnnConexao
                        rstSubGrupo.Open SqlViewSubGrupo, , adOpenKeyset, adCmdTable
                        SListViewSubGrupo
                    End If
 
        End Select
        Rem ******************************************************************************
End Sub

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
          On Error GoTo errSOpenTable
          
          Select Case argForm
                   Case "SubGrupo"
                           If argFlag Then rstSubGrupo.Close
                           Set rstSubGrupo = CreateObject("ADODB.RecordSet")
                           Set rstSubGrupo.ActiveConnection = CnnConexao
                           rstSubGrupo.Open SqlViewSubGrupo, , adOpenKeyset, adCmdTable
                   Case "Grupo"
                           Set rstGrupo = CreateObject("ADODB.RecordSet")
                           Set rstGrupo.ActiveConnection = CnnConexao
                           'If argFlag Then rstGrupo.Close
                           rstGrupo.Open SqlViewGrupo, , adOpenKeyset, adCmdTable
          End Select
          
errSOpenTable:
          S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Grupos"
            .PassVarWhoOrder = "Codigo|Descricao"
            .PassVarWhoTitule = "Relatório de Grupos e SubGrupos"
            .PassVarWhoCheck = "Selecione aqui todos os Grupos e/ou SubGrupos"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPListView_GrupoSubGrupo_Code", "SPListView_GrupoSubGrupo")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Grupo"
            .Show
        End With
End Sub

Private Sub SListViewGrupo()
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                  With ListViewGrupo
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Código", 800, lvwColumnRight
                       .ColumnHeaders.Add , , "Grupo", 2000, lvwColumnLeft
                       .SortKey = 1
                  End With
          
                  If rstGrupo.RecordCount = 0 Then
                     S_EndOFMessage
                     Exit Sub
                  End If
        
                  S_Message "Carga de registro..."
                           If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
                           Do While Not rstGrupo.EOF
                                    Let CountForBar = CountForBar + 1
                                    Set LiGrupoID = ListViewGrupo.ListItems.Add(, "ID" & Str(rstGrupo!ID_Grupo), rstGrupo!ID_Grupo)
                                    LiGrupoID.SubItems(1) = IIf(IsNull(rstGrupo!Codigo), vbNullString, rstGrupo!Codigo)
                                    LiGrupoID.SubItems(2) = IIf(IsNull(rstGrupo!Descricao), vbNullString, rstGrupo!Descricao)
                                    
                                    rstGrupo.MoveNext
                           Loop
                           
        S_EndOFMessage
End Sub

Private Sub SListViewSubGrupo()
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                  With ListViewSubGrupo
                       .ColumnHeaders.Clear
                       .ListItems.Clear
                       .ColumnHeaders.Add , , "ID", 0
                       .ColumnHeaders.Add , , "Código", 800, lvwColumnCenter
                       .ColumnHeaders.Add , , "SubGrupo", 4280, lvwColumnLeft
                       .SortKey = 1
                  End With
                  
                  If rstSubGrupo.RecordCount = 0 Then
                     S_EndOFMessage
                     Exit Sub
                  End If
        
                  S_Message "Carga de registro..."
                            If rstSubGrupo.RecordCount > 0 Then rstSubGrupo.MoveFirst
                            Do While Not rstSubGrupo.EOF
                                     Let CountForBar = CountForBar + 1
                                     Set LiSubGrupoID = ListViewSubGrupo.ListItems.Add(, "ID" & Str(rstSubGrupo!ID_SubGrupo), rstSubGrupo!ID_SubGrupo)
                                     LiSubGrupoID.SubItems(1) = IIf(IsNull(rstSubGrupo!Codigo), vbNullString, rstSubGrupo!Codigo)
                                     LiSubGrupoID.SubItems(2) = IIf(IsNull(rstSubGrupo!SubGrupo), vbNullString, rstSubGrupo!SubGrupo)
                                     
                                    rstSubGrupo.MoveNext
                            Loop
                            
        S_EndOFMessage
End Sub


Private Sub SToNew(aTipo As String)
        On Error GoTo errGoSToNew
               
        S_Message "Limpando campos para novas entradas..."
                        Select Case aTipo
                               Case "Grupo"
                                    txtCodigo.Text = vbNullString
                                    txtDescricao.Text = vbNullString
                                    txtIDGrupo.Text = vbNullString
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    OptionCentroCusto(1).Value = 1
                                    
                                    txtCodigo.SetFocus
                                    
                                    Let lSave = False: S_Buttom "IO", lSave, Me
                                    S_ShotCutKeyBaseboard rstGrupo.AbsolutePosition, rstGrupo.RecordCount, Me
                               Case "SubGrupo"
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    
                                    txtCodigoSubGrupo.SetFocus
                                    S_ShotCutKeyBaseboard rstSubGrupo.AbsolutePosition, rstSubGrupo.RecordCount, Me
                               Case Else
                                    txtCodigo.Text = vbNullString
                                    txtDescricao.Text = vbNullString
                                    txtIDGrupo.Text = vbNullString
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    OptionCentroCusto(1).Value = 1
                                    
                                    txtCodigoSubGrupo.Text = vbNullString
                                    txtDescricaoSubGrupo.Text = vbNullString
                                    txtIDSubGrupo.Text = vbNullString
                                    ListViewSubGrupo.ListItems.Clear
                  
                                    txtCodigo.SetFocus
                                    Let lSave = False: S_Buttom "IO", lSave, Me
                                    S_ShotCutKeyBaseboard rstGrupo.AbsolutePosition, rstGrupo.RecordCount, Me
                        End Select
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToSave(aTipo As String)
        
        On Error GoTo GoSToSave
       
        S_Message "Consistindo dados para gravação..."
        Select Case aTipo
               Case "SubGrupo"
                    If Not FGrupo("CodigoSub") Then Exit Sub
                    
                    S_Message "Gravando..."
                                   With rstSubGrupo
                                          If Trim(txtIDSubGrupo.Text) = vbNullString Then
                                              .AddNew
                                          Else
                                              If .RecordCount > 0 Then .MoveFirst
                                              .Find "ID_SubGrupo=" & txtIDSubGrupo.Text
                                          End If
                                          !ID_Empresa = EmpresaID
                                          !ID_Grupo = txtIDGrupo.Text
                                          !Codigo = txtCodigoSubGrupo.Text
                                          !SubGrupo = txtDescricaoSubGrupo.Text
                                          
                                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                                          .Update
                                          .Requery
                                          If txtIDSubGrupo.Text = vbNullString Then txtIDSubGrupo.Text = !ID_SubGrupo
                                          
                                          Rem *** Refazer a consulta do listview ***
                                          Let SqlViewSubGrupo = "SELECT * " & _
                                              "From Cadastro_SubGrupos " & _
                                              "Where (((Cadastro_SubGrupos.ID_Grupo)=" & txtIDGrupo.Text & _
                                              ") And ((Cadastro_SubGrupos.FlagExclusao) = False)) " & _
                                              "ORDER BY Cadastro_SubGrupos.Codigo"
                                         .Close
                                         Set rstSubGrupo = CreateObject("ADODB.Recordset")
                                         Set rstSubGrupo.ActiveConnection = CnnConexao
                                         rstSubGrupo.Open SqlViewSubGrupo, , adOpenKeyset, adCmdTable
                                         SListViewSubGrupo
                                  End With
                                  'SToNew "SubGrupo"
               Case "Grupo"
                    If Not FGrupo("Grupo") Then Exit Sub
                    S_Message "Gravando..."
                                   With rstGrupo
                                        If Trim(txtIDGrupo.Text) = vbNullString Then
                                           .AddNew
                                        Else
                                            If .RecordCount > 0 Then .MoveFirst
                                            .Find "ID_Grupo=" & txtIDGrupo.Text
                                        End If
                                        !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
                                        !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                                        !Tipo = OptionCentroCusto(0).Value
                                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                                        
                                        .Update
                                
                                        'atualiza o ID
                                        txtIDGrupo.Text = !ID_Grupo
                                        
                                        .Requery
                                  End With
                                  SListViewGrupo
        End Select
        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
        
GoSToSave:
        Let lSave = False: S_Buttom "IO", lSave, Me
        S_EndOFMessage
  
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstGrupo, MOVE_FIRST, Me) Then SToLoad "Grupo"
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstGrupo, MOVE_PREVIOUS, Me) Then SToLoad "Grupo"
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstGrupo, MOVE_NEXT, Me) Then SToLoad "Grupo"
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstGrupo, MOVE_LAST, Me) Then SToLoad "Grupo"
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Cadastro_Grupos|ID_Grupo/Codigo/Descricao|ID_Grupo/Codigo/Descricao|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
       
        On Error GoTo errGoSToExclude

        PictureCentroCusto.Top = (Me.Height - PictureCentroCusto.Height) / 2
        PictureCentroCusto.Left = (Me.Width - PictureCentroCusto.Width) / 2
        PictureCentroCusto.Visible = True
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToLoad(aTipo As String)
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToLoad
        End If
           
        S_Message "Inicializando carga do Grupo/SubGrupo"
                        Select Case aTipo
                               Case "Grupo"
                                       With rstGrupo
                                              If .EOF And .BOF Then Exit Sub
                                              txtIDGrupo.Text = !ID_Grupo
                                              If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                                              If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
                                              If !Tipo Then
                                                 OptionCentroCusto(0).Value = True
                                              Else
                                                 OptionCentroCusto(1).Value = True
                                              End If
                                                   
                                              FrameCentroCusto(1).Caption = "Grupo: " & !Descricao & ":"
                                              S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                                      End With
                               Case "SubGrupo"
                                      With rstSubGrupo
                                            txtIDSubGrupo.Text = !ID_SubGrupo
                                            txtCodigoSubGrupo.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                            txtDescricaoSubGrupo.Text = IIf(IsNull(!SubGrupo), vbNullString, !SubGrupo)
                                            
                                            S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                                      End With
                        End Select
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
End Sub

Private Function FGrupo(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistência dos dados..."
        Select Case Aba
               Case "Codigo"
                    If Trim(txtCodigo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Código não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
               Case "CodigoSub"
                    If Trim(txtCodigoSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Código não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If Len(txtCodigoSubGrupo.Text) > 2 Then txtCodigoSubGrupo.Text = Format(F_OnlyNumbers(txtCodigoSubGrupo.Text), "@.@@")
               Case "Descricao"
                    If Trim(txtDescricao.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Descrição não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
              Case "DescricaoSub"
                    If Trim(txtDescricaoSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Campo em branco...", _
                                "O Campo Descrição não pode ficar vazio...", _
                                "Validação de Campo..."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Codigo": txtCodigo.SetFocus
                  Case "CodigoSub": txtCodigoSubGrupo.SetFocus
                  Case "Descricao": txtDescricao.SetFocus
                  Case "DescricaoSub": txtDescricaoSubGrupo.SetFocus
           End Select
        End If
        
        FGrupo = Flag
        S_EndOFMessage
End Function


Private Sub CommandCentroCusto_Click(Index As Integer)
        Select Case Index
               Case 3  '
                    PictureCentroCusto.Visible = False
               Case 0
                    If Trim(txtIDGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                 "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
                                
                    If MsgBox("Deseja realmente Excluir este Grupo ?", _
                              vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                              "Pedido de Exclusão...") = vbNo Then Exit Sub
                                
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_Grupos", txtIDGrupo.Text, "Grupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       SToNew "Grupo1"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    SOpenTable "Grupo", SqlViewGrupo, True
                                    SToNew "Grupo"
                                    SListViewGrupo
                    
               Case 1
                    If Trim(txtIDSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                 "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
        
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_SubGrupos", txtIDSubGrupo.Text, "SubGrupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       SToNew "SubGrupo"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    SOpenTable "SubGrupo", SqlViewSubGrupo, True
                                    SListViewSubGrupo
                                    SToNew "Grupo"
        End Select
        
GoCommandCentroCusto:
        PictureCentroCusto.Visible = False
        S_EndOFMessage
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "GRUP_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "GRUP_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "GRUP_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "GRUP_SAVE") Then SToSave "Grupo"
                   Case vbKeyF8: If F_Password(IDUsuario, "GRUP_NEW") Then SToNew "Grupo"
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "GRUP_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "GRUP_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "GRUP_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "GRUP_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit

        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Grupo e SubGrupos..."
                  Let VersaoWin = "V1.0.0.0 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Grupos e SubGrupos", "Grupo/Sub-Grupo", False, True
        Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Grupos") Then GoTo GoForm_Load
        
        S_Message "Estabelecendo conexâo com o Servidor de Dados"
                  Let SqlViewSubGrupo = "Select * From Cadastro_SubGrupos " & _
                                        "Where ((Cadastro_SubGrupos.FlagExclusao)=False) " & _
                                        "Order by Cadastro_SubGrupos.SubGrupo"
                  Let SqlViewGrupo = "Select * From Cadastro_Grupos " & _
                                     "Where ((Cadastro_Grupos.FlagExclusao)=False) " & _
                                     "Order by Cadastro_Grupos.Descricao"
                  Let SqlViewConsulta = "Select Cadastro_Grupos.ID_Grupo, Cadastro_Grupos.Descricao " & _
                                        "From Cadastro_Grupos " & _
                                        "Where ((Cadastro_Grupos.FlagExclusao)=False) " & _
                                        "Order by Cadastro_Grupos.Descricao"

        S_Message "Abrindo tabela de Sub Grupo "
                  Set rstSubGrupo = CreateObject("ADODB.RecordSet")
                  Set rstSubGrupo.ActiveConnection = CnnConexao
                  rstSubGrupo.Open SqlViewSubGrupo, , adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela de Grupo"
                  Set rstGrupo = CreateObject("ADODB.RecordSet")
                  Set rstGrupo.ActiveConnection = CnnConexao
                  rstGrupo.Open SqlViewGrupo, , adOpenKeyset, adCmdTable
        S_Message "Abrindo tabela Para Consultas"
                  Set rstConsulta = CreateObject("ADODB.RecordSet")
                  Set rstConsulta.ActiveConnection = CnnConexao
                  rstConsulta.Open SqlViewConsulta, , adOpenKeyset, adCmdTable
        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  S_ShotCutKeyBaseboard rstGrupo.AbsolutePosition, rstGrupo.RecordCount, Me
                  Let pRecordCountActual = rstGrupo.RecordCount
        
        SListViewGrupo
        
        S_Senha
      
errGoForm_Load:
        S_EndOFMessage
          Exit Sub
GoForm_Load:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no GRUPo de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstGrupo.Close
        Set rstGrupo = Nothing
        rstSubGrupo.Close
        Set rstSubGrupo = Nothing
        rstConsulta.Close
End Sub

Private Sub ListViewGrupo_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewGrupo, ColumnHeader.Index - 1
End Sub

Private Sub ListViewGrupo_Click()
          With ListViewGrupo
               'SFindGroupSubGroup .ListItems(.SelectedItem.Index).ListSubItems(1), "PrimeiroGrupo"
               SFindGroupSubGroup .ListItems(.SelectedItem.Index).ListSubItems(1), "PrimeiroNivel"
          End With
End Sub

Private Sub ListViewSubGrupo_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewSubGrupo, ColumnHeader.Index - 1
End Sub

Private Sub ListViewSubGrupo_DblClick()
        Let SqlView = "ID_SubGrupo=" & Trim(Mid$((ListViewSubGrupo.SelectedItem.Key), 4, Len(ListViewSubGrupo.SelectedItem.Key) - 3))
        If rstSubGrupo.RecordCount > 0 Then rstSubGrupo.MoveFirst
        rstSubGrupo.Find SqlView
        If Not rstSubGrupo.EOF Then SToLoad "SubGrupo"
       
        txtDescricaoSubGrupo.SetFocus
        SFindGroupSubGroup txtCodigoSubGrupo.Text, "SegundoNivel"
End Sub

Private Sub mcroundbuttonCentroCusto_Click(Index As Integer)
     Select Case Index
               Case 3  '
                    PictureCentroCusto.Visible = False
               Case 0
                    If Trim(txtIDGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                 "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
                                
                    If MsgBox("Deseja realmente Excluir este Grupo ?", _
                              vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                              "Pedido de Exclusão...") = vbNo Then Exit Sub
                                
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_Grupos", txtIDGrupo.Text, "Grupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       rstGrupo.Requery
                                       SToNew "Grupo1"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    'SOpenTable "Grupo", SqlViewGrupo, True
                                    SToNew "Grupo"
                                    SListViewGrupo
                    
               Case 1
                    If Trim(txtIDSubGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                 "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                 "Exclusão cancelada..."
                       GoTo GoCommandCentroCusto
                    End If
        
                    S_Message "Excluindo registro..."
                                    If F_ExcludeRegister("Cadastro_SubGrupos", txtIDSubGrupo.Text, "SubGrupo") Then
                                       MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                                       rstSubGrupo.Requery
                                       SToNew "SubGrupo"
                                    Else
                                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                                    End If
                                    'SOpenTable "SubGrupo", SqlViewSubGrupo, True
                                    SListViewSubGrupo
                                    SToNew "Grupo"
        End Select
        
GoCommandCentroCusto:
        PictureCentroCusto.Visible = False
        S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew "Carlos"
               Case 7: SToSave "Grupo"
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

Private Sub OptionCentroCusto_Click(Index As Integer)
        OptionCentroCusto(0).FontBold = False
        OptionCentroCusto(1).FontBold = False
        OptionCentroCusto(Index).FontBold = OptionCentroCusto(Index).Value
End Sub

Private Sub txtAutomatico_Change()
          If Trim(txtAutomatico.Text) <> vbNullString Then SFindGroupSubGroup txtAutomatico.Text, "PrimeiroNivel"
End Sub


Private Sub txtCodigoSubGrupo_GotFocus()
        txtCodigoSubGrupo.SelLength = txtCodigoSubGrupo.MaxLength
        txtCodigoSubGrupo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigoSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FGrupo("CodigoSub") Then
               With rstSubGrupo
                      If .RecordCount > 0 Then .MoveFirst
                      If Trim(txtIDGrupo.Text) <> vbNullString Then
                        .Filter = "ID_Grupo=" & txtIDGrupo.Text & " and Codigo='" & F_Zero(txtCodigoSubGrupo.Text, 2) & "'"
                        If .RecordCount > 0 Then SToLoad "SubGrupo"
                        .Filter = vbNullString
                      End If
               End With
               txtDescricaoSubGrupo.SetFocus
            End If
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCodigoSubGrupo_LostFocus()
        With txtCodigoSubGrupo
             .BackColor = IniColorLostFocus
              .Text = F_Zero(.Text, 2)
              SFindGroupSubGroup .Text, "SegundoNivel"
        End With
End Sub

Private Sub txtDescricao_Change()
        Me.Caption = "Tabela de Centro Custo: " & txtCodigo.Text & " - " & txtDescricao.Text
End Sub

Private Sub txtCodigo_GotFocus()
        txtCodigo.SelLength = txtCodigo.MaxLength
        txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FGrupo("Codigo") Then
               If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
               rstGrupo.Find "Codigo='" & txtCodigo.Text & "'"
               If Not rstGrupo.EOF Then SToLoad "Grupo"
       
               txtDescricao.SetFocus
            End If
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        With txtCodigo
             .BackColor = IniColorLostFocus
             txtCodigoSubGrupo.Enabled = Len(.Text) > 0
             txtDescricaoSubGrupo.Enabled = Len(.Text) > 0
             
             .Text = F_Zero(.Text, 2)
             SFindGroupSubGroup .Text, "PrimeiroNivel"
        End With
End Sub

Private Sub TxtCodigo_Change()
        LockButton True
        txtCodigoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtDescricaoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtCodigoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtDescricaoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
End Sub

Private Sub txtDescricao_GotFocus()
        txtDescricao.SelLength = txtDescricao.MaxLength
        txtDescricao.BackColor = IniColorGoFocus
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FGrupo("Descricao") Then
              SToSave "Grupo"
              If txtCodigoSubGrupo.Enabled Then txtCodigoSubGrupo.SetFocus
           End If
        End If
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoSubGrupo_GotFocus()
        txtDescricaoSubGrupo.SelLength = txtDescricaoSubGrupo.MaxLength
        txtDescricaoSubGrupo.BackColor = IniColorGoFocus
        txtCodigoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
        txtDescricaoSubGrupo.Enabled = Len(txtCodigo.Text) > 0
End Sub

Private Sub txtDescricaoSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FGrupo("DescricaoSub") Then
              SToSave "SubGrupo"
              txtIDSubGrupo.Text = vbNullString
              txtCodigoSubGrupo.Text = vbNullString
              txtDescricaoSubGrupo.Text = vbNullString
              txtCodigoSubGrupo.SetFocus
           End If
        End If
End Sub

Private Sub txtDescricaoSubGrupo_LostFocus()
        txtDescricaoSubGrupo.BackColor = IniColorLostFocus
End Sub








