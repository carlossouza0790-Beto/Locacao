VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Empresas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Empresas"
   ClientHeight    =   7620
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11970
   ForeColor       =   &H00808000&
   Icon            =   "Empresas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   11970
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6015
      Left            =   10560
      ScaleHeight     =   6015
      ScaleWidth      =   1335
      TabIndex        =   65
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   66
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
         Picture         =   "Empresas.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   720
         TabIndex        =   67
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
         Picture         =   "Empresas.frx":0F5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   -120
         TabIndex        =   68
         ToolTipText     =   "Relatórios"
         Top             =   1440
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
         Picture         =   "Empresas.frx":1BAE
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   69
         ToolTipText     =   "Pesquisa"
         Top             =   2160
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
         Picture         =   "Empresas.frx":38B8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   70
         ToolTipText     =   "Exclusão da Empresa."
         Top             =   3000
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
         Picture         =   "Empresas.frx":470A
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   71
         ToolTipText     =   "Gravar ou Alterar uma Empresa"
         Top             =   3720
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
         Picture         =   "Empresas.frx":4A24
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   72
         ToolTipText     =   "Incluir uma novo Empresa"
         Top             =   4560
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
         Picture         =   "Empresas.frx":4E76
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   73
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
         Picture         =   "Empresas.frx":5758
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   74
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
         Picture         =   "Empresas.frx":63AA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   9
         Left            =   0
         TabIndex        =   75
         ToolTipText     =   "Sair do cadastro de Empresas"
         Top             =   5280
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
         Picture         =   "Empresas.frx":6FFC
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Empresas.frx":715B
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   61
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin TabDlg.SSTab SSTabEmpresas 
      Height          =   6135
      Left            =   45
      TabIndex        =   13
      Top             =   960
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10821
      _Version        =   393216
      TabOrientation  =   1
      Tab             =   2
      TabHeight       =   706
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Empresa"
      TabPicture(0)   =   "Empresas.frx":279A5
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameEmpresas(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Contatos"
      TabPicture(1)   =   "Empresas.frx":279C1
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameEmpresas(2)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "e-Mails"
      TabPicture(2)   =   "Empresas.frx":279DD
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "FrameEmpresas(1)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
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
         Index           =   1
         Left            =   120
         TabIndex        =   37
         Top             =   45
         Width           =   10215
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
            TabIndex        =   55
            Top             =   960
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSComctlLib.ListView ListViewEmail 
            Height          =   4455
            Left            =   120
            TabIndex        =   53
            Top             =   960
            Width           =   9375
            _ExtentX        =   16536
            _ExtentY        =   7858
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
         Begin VB.TextBox txtDestinatario 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   120
            MaxLength       =   20
            TabIndex        =   47
            Top             =   600
            Width           =   1935
         End
         Begin VB.TextBox txtEmail 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2040
            MaxLength       =   100
            TabIndex        =   46
            Top             =   600
            Width           =   3735
         End
         Begin VB.TextBox txtHomePage 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   5760
            MaxLength       =   100
            TabIndex        =   45
            Top             =   600
            Width           =   3735
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Destinatário"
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
            TabIndex        =   50
            Top             =   360
            Width           =   1185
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
            TabIndex        =   49
            Top             =   360
            Width           =   690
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
            TabIndex        =   48
            Top             =   360
            Width           =   1110
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   0
            Left            =   9600
            Picture         =   "Empresas.frx":279F9
            Top             =   240
            Width           =   480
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
         Height          =   5535
         Index           =   2
         Left            =   -74880
         TabIndex        =   35
         Top             =   45
         Width           =   10215
         Begin VB.CommandButton CommandButtonContatos 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Left            =   6000
            Picture         =   "Empresas.frx":282C3
            Style           =   1  'Graphical
            TabIndex        =   56
            Top             =   600
            Width           =   375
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
            TabIndex        =   54
            Top             =   1080
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSMask.MaskEdBox MaskDescricao 
            Height          =   300
            Left            =   1440
            TabIndex        =   52
            Top             =   600
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   529
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin MSComctlLib.ListView ListViewContatos 
            Height          =   4455
            Left            =   120
            TabIndex        =   51
            Top             =   960
            Width           =   9375
            _ExtentX        =   16536
            _ExtentY        =   7858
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
         Begin VB.TextBox txtObservacaoContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6360
            MaxLength       =   20
            TabIndex        =   40
            Top             =   600
            Width           =   3135
         End
         Begin VB.TextBox txtNomeContato 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3360
            MaxLength       =   20
            TabIndex        =   39
            Top             =   600
            Width           =   2655
         End
         Begin SimpleCombo.Combo ComboTipoContato 
            Height          =   315
            Left            =   120
            TabIndex        =   38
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
            TabIndex        =   44
            Top             =   360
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
            Left            =   3360
            TabIndex        =   43
            Top             =   360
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
            Left            =   1440
            TabIndex        =   42
            Top             =   360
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
            Left            =   120
            TabIndex        =   41
            Top             =   360
            Width           =   510
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   2
            Left            =   9600
            Picture         =   "Empresas.frx":283AD
            Top             =   240
            Width           =   480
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
         Height          =   5535
         Index           =   0
         Left            =   -74880
         TabIndex        =   14
         Top             =   75
         Width           =   10215
         Begin mccommandv102.mcroundbutton mcroundbuttonFoto 
            Height          =   375
            Left            =   7560
            TabIndex        =   59
            Top             =   5040
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   661
            Caption         =   "Incluir Foto"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BackColor       =   14215660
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
            Left            =   7200
            Locked          =   -1  'True
            TabIndex        =   58
            Text            =   "r"
            Top             =   2520
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.PictureBox PictureFoto 
            AutoRedraw      =   -1  'True
            Height          =   1935
            Left            =   7560
            ScaleHeight     =   1875
            ScaleWidth      =   2355
            TabIndex        =   57
            Top             =   3120
            Width           =   2415
         End
         Begin VB.PictureBox PictureBg 
            BackColor       =   &H0000FF00&
            Height          =   375
            Left            =   8760
            ScaleHeight     =   315
            ScaleWidth      =   915
            TabIndex        =   36
            Top             =   1200
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtFantasia 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   4
            Top             =   1080
            Width           =   6495
         End
         Begin VB.TextBox txtInscricaoEstadual 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   7920
            MaxLength       =   20
            TabIndex        =   2
            Top             =   360
            Width           =   2055
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   4
            Left            =   2640
            Picture         =   "Empresas.frx":286B7
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   3240
            Width           =   375
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   3
            Left            =   6360
            Picture         =   "Empresas.frx":2A3B1
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   2
            Left            =   6360
            Picture         =   "Empresas.frx":2C0AB
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   2520
            Width           =   375
         End
         Begin VB.TextBox txtEstado 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   2
            TabIndex        =   11
            Top             =   3240
            Width           =   975
         End
         Begin VB.TextBox txtCidade 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   10
            Top             =   2880
            Width           =   4695
         End
         Begin VB.TextBox txtBairro 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   9
            Top             =   2520
            Width           =   4695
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
            TabIndex        =   18
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   1
            Left            =   9600
            Picture         =   "Empresas.frx":2DDA5
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   720
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtIDEmpresa 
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
            TabIndex        =   16
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   0
            Left            =   2880
            Picture         =   "Empresas.frx":2FA9F
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   1440
            Width           =   375
         End
         Begin VB.TextBox txtObservacao 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   1740
            Left            =   1680
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   12
            Top             =   3615
            Width           =   5055
         End
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   8
            Top             =   2160
            Width           =   8295
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8880
            MaxLength       =   10
            TabIndex        =   7
            Top             =   1800
            Width           =   1095
         End
         Begin VB.TextBox txtCodigo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H8000000F&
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
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   5
            TabIndex        =   0
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtCnpj 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3960
            MaxLength       =   20
            TabIndex        =   1
            Top             =   360
            Width           =   1935
         End
         Begin VB.TextBox txtNome 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   100
            TabIndex        =   3
            Top             =   720
            Width           =   7935
         End
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   6
            Top             =   1800
            Width           =   6495
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1680
            TabIndex        =   5
            Top             =   1440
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   32
            Left            =   600
            TabIndex        =   34
            Top             =   1080
            Width           =   1020
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Inscrição Estadual:"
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
            Left            =   6000
            TabIndex        =   33
            Top             =   360
            Width           =   1905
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
            Left            =   360
            TabIndex        =   32
            Top             =   3600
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
            Left            =   210
            TabIndex        =   31
            Top             =   2160
            Width           =   1410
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
            Left            =   8400
            TabIndex        =   30
            Top             =   1800
            Width           =   420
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
            Left            =   840
            TabIndex        =   29
            Top             =   2880
            Width           =   750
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
            Left            =   840
            TabIndex        =   28
            Top             =   3240
            Width           =   765
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CNPJ:"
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
            Left            =   3240
            TabIndex        =   27
            Top             =   360
            Width           =   615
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
            Left            =   1170
            TabIndex        =   26
            Top             =   1440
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
            Left            =   975
            TabIndex        =   25
            Top             =   2520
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
            Left            =   615
            TabIndex        =   24
            Top             =   1800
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
            Left            =   915
            TabIndex        =   23
            Top             =   720
            Width           =   705
         End
         Begin VB.Label labEmpresa 
            Appearance      =   0  'Flat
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
            Index           =   0
            Left            =   795
            TabIndex        =   22
            Top             =   360
            Width           =   825
         End
         Begin VB.Image imaEmpresa 
            Height          =   480
            Index           =   1000
            Left            =   120
            Picture         =   "Empresas.frx":31799
            Top             =   360
            Width           =   480
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   11970
      _ExtentX        =   21114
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
      Picture         =   "Empresas.frx":31AA3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   12000
      Y1              =   7200
      Y2              =   7200
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   3
      Left            =   9480
      TabIndex        =   64
      ToolTipText     =   "Navegar entre as abas para trás."
      Top             =   7200
      Width           =   495
      VariousPropertyBits=   19
      PicturePosition =   262148
      Size            =   "873;661"
      Picture         =   "Empresas.frx":31ABF
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   2
      Left            =   9960
      TabIndex        =   63
      ToolTipText     =   "Navegar entre as abas para frente."
      Top             =   7200
      Width           =   495
      VariousPropertyBits=   19
      PicturePosition =   262148
      Size            =   "873;661"
      Picture         =   "Empresas.frx":31DD9
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10440
      TabIndex        =   60
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7200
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
End
Attribute VB_Name = "Empresas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer

Dim rstEmpresas As New ADODB.Recordset
Dim rstEmpresasContato As New ADODB.Recordset
Dim rstEmpresasEmail As New ADODB.Recordset

Dim SqlViewEmpresa As String
Dim SqlViewEmpresaContato As String
Dim SqlViewEmpresaEmail As String


Dim LiEmpresaID As ListItem
Dim LiContatosID As ListItem
Dim LiEmailID As ListItem
Dim VersaoWin As String
Dim CountControl As Integer

Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
End Sub

Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabEmpresas
            .TabEnabled(1) = argFlag
            .TabEnabled(2) = argFlag
        End With
        
        CommandButtonRodape(2).Enabled = argFlag
        CommandButtonRodape(3).Enabled = argFlag
End Sub

Private Sub SToRubber()
        Let CountAll = 0

        Select Case SSTabEmpresas.Tab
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
                    txtCidade.Text = vbNullString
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

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o código da Empresa.", "Busca pelo Código da Empresa.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstEmpresas
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Empresa=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhuma Empresa foi encontrada com o código pedido.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é código da Empresa.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub

Private Sub SListViewGradeEmail()
        With txtIDEmpresa
            If Trim(.Text) = vbNullString Then
               .Text = 0
            End If
        End With
        
        S_Message "Carregando Consulta..."
                  Dim Cmd As New ADODB.Command
                  Dim rstListViewEmail As New ADODB.Recordset
           
                  Set Cmd.ActiveConnection = CnnConexao
                  Cmd.CommandText = "SPListView_CadastroEmpresasEmail"
                  Set rstListViewEmail = Cmd.Execute(, Array(txtIDEmpresa.Text), adCmdStoredProc)
                  
        S_Message "Cria o cabeçalho..."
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
                       S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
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

Private Sub SToLoadEmail()
        If IniToEnvironmentTratamentoDeErros Then
              On Error GoTo 0
        Else
               On Error GoTo errGoSToLoad
        End If

        SToNewContato
                    
        With rstEmpresasEmail
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDEmail.Text = !ID_Email
                        If Not IsNull(!Contato) Then txtDestinatario.Text = !Contato
                        If Not IsNull(!Email) Then txtEmail.Text = !Email
                        If Not IsNull(!Homepage) Then txtHomePage.Text = !Homepage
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
                  S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
        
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
                  S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
        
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
                    
        With rstEmpresasContato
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

Private Sub SViewContato()
        Dim Criterio As String
        
        With ListViewContatos
             Let Criterio = "ID_Contatos=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
        End With
        
        With rstEmpresasContato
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
        
        With rstEmpresasEmail
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoadEmail
        End With
End Sub

Private Sub SListViewGradeContato()
        With txtIDEmpresa
            If Trim(.Text) = vbNullString Then
               .Text = 0
            End If
        End With
        
        S_Message "Carregando Consulta..."
                  Dim Cmd As New ADODB.Command
                  Dim rstListViewContato As New ADODB.Recordset
           
                  Set Cmd.ActiveConnection = CnnConexao
                  Cmd.CommandText = "SPListView_CadastroEmpresasContatos"
                  Set rstListViewContato = Cmd.Execute(, Array(txtIDEmpresa.Text), adCmdStoredProc)
                  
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
                       S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiContatosID = ListViewContatos.ListItems.Add(, "ID" & Str(!ID_Contatos), !ID_Contatos)
                                   LiContatosID.SubItems(1) = IIf(IsNull(!Tipo), vbNullString, !Tipo)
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

Private Sub SToSaveEmail()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        S_Message "Gravando..."
                With rstEmpresasEmail
                     If Trim(txtIDEmpresa.Text) = vbNullString Then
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
                         !ID_Empresa = txtIDEmpresa.Text
                         !Contato = IIf(Trim(txtDestinatario.Text) = vbNullString, Null, txtDestinatario.Text)
                         !Email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                         !Homepage = IIf(Trim(txtHomePage.Text) = vbNullString, Null, txtHomePage.Text)
                         If IsNull(!DataCadastro) Then !DataCadastro = Date
                         .Update
                         Rem ***
                         
                         SToNewEmail
                         SListViewGradeEmail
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

        S_Message "Consistindo dos dados para gravação..."
                If Not FEmpresa("Tipo", 1) Then GoTo GoSToSave
                        
        S_Message "Gravando..."
                With rstEmpresasContato
                     If Trim(txtIDEmpresa.Text) = vbNullString Then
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
                         !ID_Empresa = txtIDEmpresa.Text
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

Public Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer
        
        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
              SendKeysA 34, True
        Next
End Sub

Private Function FNextCodigo() As Integer
          With rstEmpresas
                 .MoveFirst
                 .MoveLast
                 FNextCodigo = !ID_Cliente + 1
                 .MoveFirst
          End With
End Function

Private Sub SOpenTable(argForm As String, argView As String, argFlag As Boolean)
         'On Error GoTo ErrSOpenTabe
          
         If argFlag Then rstEmpresas.Close
         Set rstEmpresas = CreateObject("ADODB.RecordSet")
         Set rstEmpresas.ActiveConnection = CnnConexao
         rstEmpresas.Open SqlViewEmpresa, , adOpenKeyset, adCmdTable
End Sub

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "mascep": If IniRegisterResearchCep Then butTable(0).Value = True
                   Case "txtnome": butTable(1).Value = True
                   Case "txtbairro": butTable(2).Value = True
                   Case "txtcidade": butTable(3).Value = True
                   Case "txtestado": butTable(4).Value = True
        End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstEmpresas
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

Private Sub SToolTipText(argField)
'          Dim MessageToolTipText As String
'
'          Let MessageToolTipText = rstEmpresas.Fields(argField).Properties("Description").Value & " (" & _
'                                              rstEmpresas.Fields(argField).Properties("Size").Value & " Posição(ões))"
'
'          If IniActionToolTipText Then
'             Select Case argField
'                      Case "Codigo":               txtCodigo.ToolTipText = MessageToolTipText
'                      Case "Cnpj":                  txtCnpj.ToolTipText = MessageToolTipText
'                      Case "Inscricaoestadual": txtInscricaoEstadual.ToolTipText = MessageToolTipText
'                      Case "Nome":                 txtNome.ToolTipText = MessageToolTipText
'                      Case "Fantasia":             txtFantasia.ToolTipText = MessageToolTipText
'                      Case "Endereco":            txtEndereco.ToolTipText = MessageToolTipText
'                      Case "Numero":              txtNro.ToolTipText = MessageToolTipText
'                      Case "Complemento":      txtComplemento.ToolTipText = MessageToolTipText
'                      Case "Bairro":                txtBairro.ToolTipText = MessageToolTipText
'                      Case "Cidade":               txtCidade.ToolTipText = MessageToolTipText
'                      Case "Estado":               txtEstado.ToolTipText = MessageToolTipText
'                      Case "Observacao":        txtObservacao.ToolTipText = MessageToolTipText
'                      Case "DDD1":                 txtDDD1.ToolTipText = MessageToolTipText
'                      Case "DDD2":                 txtDDD2.ToolTipText = MessageToolTipText
'                      Case "DDD3":                 txtDDD3.ToolTipText = MessageToolTipText
'                      Case "DDD4":                 txtDDD4.ToolTipText = MessageToolTipText
'                      Case "DDDFax":              txtDDDFax.ToolTipText = MessageToolTipText
'                      Case "DDDCelular":          txtDDDCelular.ToolTipText = MessageToolTipText
'                      Case "TelefoneEspecial":  txtTelefoneEspecial.ToolTipText = MessageToolTipText
'                      Case "Contato":             txtContato.ToolTipText = MessageToolTipText
'                      Case "email":                 txtEmail.ToolTipText = MessageToolTipText
'                      Case "HomePage":          txtHomePage.ToolTipText = MessageToolTipText
'             End Select
'          ElseIf IniActionAgent Then
'          End If
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FEmpresa(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        SSTabEmpresas.Tab = aAba
        Select Case aField
               Case "Tipo"
                    If ComboTipoContato.ID = 0 Then
                       S_ErroBox "Informe o tipo", _
                                 "É necessário informar o tipo.", _
                                 "Validação do Tipo."
                       Flag = False
                    End If
               Case "InscricaoEstadual"
                       If IniValidationStateRegistration Then
                          If Trim(txtEstado.Text) <> vbNullString And Trim(txtInscricaoEstadual.Text) <> vbNullString Then
                             If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                                S_ErroBox "Inscrição Estadual não é valida...", _
                                              "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                              "Validação da Inscrição Estadual..."
                                Flag = False
                            End If
                        End If
                      End If
               Case "Estado"
                      If Trim(txtEstado.Text) <> vbNullString Then
                         Flag = is_States(txtEstado.Text)
                      End If
                      If IniValidationStateRegistration Then
                         If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                            S_ErroBox "Inscrição Estadual não é valida...", _
                                          "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                          "Validação da Inscrição Estadual..."
                         End If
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
                                    "Este campo é comEmpresa somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                    "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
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
               Case "Cnpj"
                       If Trim(txtCnpj.Text) = vbNullString Then
                          S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                        "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                        "Validação de Campo..."
                          Flag = False
                       End If
                       
                       'Validacao
                       If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                          If IniValidationCnpj Then
                             If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                                S_ErroBox "O CPF é invalido", _
                                              "Pela conferência dos números que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                              "Validação de Campos..."
                                Flag = False
                             End If
                          End If
                          If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left$(txtCnpj.Text, 3) + "." + Mid$(txtCnpj.Text, 4, 3) + "." + Mid$(txtCnpj.Text, 7, 3) + "-" + Right$(txtCnpj.Text, 2)
                       Else
                          If IniValidationCnpj Then
                             If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                                     S_ErroBox "O CNPJ é invalido", _
                                                   "Pela conferência dos números que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                                   "Validação de Campos"
                                     Flag = False
                             End If
                          End If
                          If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left$(txtCnpj.Text, 2) + "." + Mid$(txtCnpj.Text, 3, 3) + "." + Mid$(txtCnpj.Text, 6, 3) + "/" + Mid$(txtCnpj.Text, 9, 4) + "-" + Right$(txtCnpj.Text, 2)
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": txtEmail.SetFocus
                  Case "Tipo": ComboTipoContato.SetFocus
                  Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "Estado": txtEstado.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
           End Select
        End If
        
        FEmpresa = Flag
End Function

Private Sub SToLastRegister()
        Dim CountForLast As Integer
        
        Select Case SSTabEmpresas.Tab
               Case 0
                    If F_NavigateRegister(rstEmpresas, MOVE_LAST, Me) Then SToLoad
               Case 1
                    ListViewContatos.SetFocus
                    For CountForLast = 1 To ListViewContatos.ListItems.Count - 1
                        SendKeysA 34, True
                    Next
                    SToLoadContato
                    ComboTipoContato.SetFocus
               Case 2
                    ListViewEmail.SetFocus
                    For CountForLast = 1 To ListViewEmail.ListItems.Count - 1
                        SendKeysA 34, True
                    Next
                    SToLoadEmail
                    txtDestinatario.SetFocus
        End Select
End Sub

Private Sub SToNextRegister()
        Select Case SSTabEmpresas.Tab
               Case 0
                    If F_NavigateRegister(rstEmpresas, MOVE_NEXT, Me) Then SToLoad
               Case 1
                    ListViewContatos.SetFocus
                    SendKeysA 34, True
                    SToLoadContato
                    ComboTipoContato.SetFocus
               Case 2
                    ListViewEmail.SetFocus
                    SendKeysA 34, True
                    SToLoadEmail
                    txtDestinatario.SetFocus
        End Select
End Sub
               
Private Sub SToPreviousRegister()
        Select Case SSTabEmpresas.Tab
               Case 0
                     If F_NavigateRegister(rstEmpresas, MOVE_PREVIOUS, Me) Then SToLoad
                    SToLoad
               Case 1
                    ListViewContatos.SetFocus
                    SendKeys "{UP}"
                    SToLoadContato
                    ComboTipoContato.SetFocus
               Case 2
                    ListViewEmail.SetFocus
                    SendKeys "{UP}"
                    SToLoadEmail
                    txtDestinatario.SetFocus
        End Select
End Sub
               
Private Sub SToFirstRegister()
        Dim CountForLast As Integer
        
        Select Case SSTabEmpresas.Tab
               Case 0
                     If F_NavigateRegister(rstEmpresas, MOVE_FIRST, Me) Then SToLoad
                    SToLoad
               Case 1
                    ListViewContatos.SetFocus
                    For CountForLast = 1 To ListViewContatos.ListItems.Count - 1
                        SendKeys "{UP}"
                    Next
                    SToLoadContato
                    ComboTipoContato.SetFocus
               Case 2
                    ListViewEmail.SetFocus
                    For CountForLast = 1 To ListViewEmail.ListItems.Count - 1
                        SendKeys "{UP}"
                    Next
                    SToLoadEmail
                    txtDestinatario.SetFocus
        End Select
End Sub
               
Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Empresas"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Empresas"
            .PassVarWhoCheck = "Selecione aqui todas as Empresas"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPReturn_CadastroEmpresas_Code", "SPReturn_CadastroEmpresas")
            .PassVarWhoFlag = True
            .PassVarWhoID = "ID_Empresa"
            .Show
        End With
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Cadastro_Empresas|ID_Empresa/Codigo/Nome/Fantasia|ID_Empresa/Código/Nome/Apelido|1|2"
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
        
        If Trim(txtIDEmpresa.Text) = vbNullString Then
           S_ErroBox "Sem Empresa ativo...", _
                         "Para poder excluir é necessário que o Empresa esteja ativo em tela.", _
                         "Exclusão cancelada..."
           GoTo GoSTExclude
        End If
                    
        If MsgBox("Deseja realmente Excluir este Empresa ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
                    
        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Cadastro_Empresas", txtIDEmpresa.Text, "Empresa") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                           SOpenTable "Cadastro_Empresas", SqlViewEmpresa, True
                           SPosicionamento
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
 
GoSTExclude:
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
                  If F_ExcludeRegister("Cadastro_EmpresasContatos", txtIDContato.Text, "Contatos") Then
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
                  If F_ExcludeRegister("Cadastro_EmpresasEmails", txtIDEmail.Text, "Email") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SListViewGradeEmail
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

Private Sub SToSave(argFlag As Boolean)
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim IDEmpresa As Integer
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FEmpresa("InscricaoEstadual", 0) Then GoTo GoSToSave
                If Not FEmpresa("Estado", 0) Then GoTo GoSToSave
                If Not FEmpresa("Email", 0) Then GoTo GoSToSave
                If Not FEmpresa("Fantasia", 0) Then GoTo GoSToSave
                If Not FEmpresa("Nome", 0) Then GoTo GoSToSave
                If Not FEmpresa("Cnpj", 0) Then GoTo GoSToSave
                        
        S_Message "Gravando..."
                With rstEmpresas
                     If Trim(txtIDEmpresa.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_Empresa=" & txtIDEmpresa.Text
                        If Not .EOF Then
                           If MsgBox("Empresa já existe, Deseja altera-la ?", _
                                     vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                     "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                           Else
                              .AddNew
                           End If
                        End If
                        
                        !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, !ID_Empresa, txtCodigo.Text)
                        !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                        !Inscricaoestadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                        !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                        !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                        !CEP = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                        !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                        !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                        !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                        !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                        !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                        !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                        
                        If Trim(txtPathFoto.Text) <> vbNullString Then
                           On Error Resume Next
                           S_SalveImage !Logotipo, txtPathFoto.Text
                        End If
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        
                       If Not argFlag Then
                          SPosicionamento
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
                        MasCep.Mask = vbNullString: MasCep.Text = vbNullString: MasCep.Mask = cMaskCep
                              
                        'STituloContatos
                        txtCnpj.SetFocus
                        S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
                        If IniToShowNewCode Then txtCodigo.Text = FNextCodigo
        
                        S_LockButton Me, False
                        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        'S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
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
                    
        With rstEmpresas
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDEmpresa.Text = !ID_Empresa
                        If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                        If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                        If Not IsNull(!Inscricaoestadual) Then txtInscricaoEstadual.Text = !Inscricaoestadual
                        If Not IsNull(!Nome) Then txtNome.Text = !Nome
                        If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                        If Not IsNull(!CEP) Then MasCep.Mask = vbNullString: MasCep.Text = !CEP
                        If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                        If Not IsNull(!numero) Then txtNro.Text = !numero
                        If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                        If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                        If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                        If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                        If Not IsNull(!Logotipo) Then
                           Set Me.PictureFoto.Picture = F_RecoverImage(!Logotipo)
                           mcroundbuttonFoto.Caption = "Remove &Foto"
                        Else
                           Me.PictureFoto.Picture = LoadPicture()
                           mcroundbuttonFoto.Caption = "Incluir &Foto"
                        End If
        End With
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        'S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "Tabela_Cep|ID_Cep/CodigoPostal/Endereco|ID_Cep/Cep/Endereco|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "MasCep"
                    Case 1
                        .PassVarWhoParameters = "Cadastro_Empresas|ID_Empresa/Codigo/Nome/Fantasia|ID_Empresa/Código/Nome/Apelido|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtNome"
                    Case 2
                        .PassVarWhoParameters = "Tabela_Bairro|ID_Bairro/Bairro|ID_Bairro/Bairro|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtBairro"
                    Case 3
                        .PassVarWhoParameters = "Tabela_Cidade|ID_Cidade/Cidade|ID_Cidade/Cidade|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtCidade"
                    Case 4
                        .PassVarWhoParameters = "Tabela_Estado|ID_Estado/Sigla/Estado|ID_Estado/Sigla/Estado|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "txtEstado"
            End Select
            .Show
        End With
End Sub

Private Sub ComboTipoContato_GotFocus()
          If IniToShowListCombo Then SendKeys "%{DOWN}"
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
        With SSTabEmpresas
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

Private Sub mcroundbuttonFoto_Click()
        If Left(mcroundbuttonFoto.Caption, 1) = "R" Then
           PictureFoto.Picture = LoadPicture()
           mcroundbuttonFoto.Caption = "Incluir &Foto"
        Else
            With PDVRetaguarda.diaCaminhos
                 .DialogTitle = "Indique qual imagem deseja agregar."
                 .InitDir = App.Path
                 .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
                 .Action = 2

                 If Not .CancelError Then
                    txtPathFoto.Text = .FileName
                    If Dir$(txtPathFoto.Text) <> vbNullString Then
                       PictureFoto.Picture = LoadPicture(txtPathFoto.Text)
                    End If
                    mcroundbuttonFoto.Caption = "Remove &Foto"
                 Else
                    PictureFoto.Picture = LoadPicture()
                    mcroundbuttonFoto.Caption = "Incluir &Foto"
                 End If
            End With
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        With SSTabEmpresas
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
                               Case 2: SToExcludeEmail
                        End Select
                   Case vbKeyF7
                        Select Case .Tab
                               Case 0: SToSave False
                               Case 1: SToSaveContato
                               Case 2: SToSaveEmail
                        End Select
                   Case vbKeyF8
                        Select Case .Tab
                               Case 0: SToNew
                               Case 1: SToNewContato
                               Case 2: SToNewEmail
                        End Select
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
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
                            SSTabEmpresas.Tab = Choose(.Tab + 1, 1, 2, 0)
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
        
        S_Message "Acionando Janela de Empresas..."
                  Let VersaoWin = "V1.0.0.2 - Cadastro de Empresas"
                  S_CenterFormsSon PDVRetaguarda, Me, 800
                  Me.Caption = VersaoWin
                  PDVRetaguarda.Menu_Empresas.Enabled = False
                  
                  With mctopbannerTela
                       '.Picture = EmpresaLogotipo
                       .BannerCaption = "Cadastro de Empresas."
                       .BannerDescription = "Cadastro."
                  End With
                  Set mctopbannerTela.PictureBackground = piclogo.Picture
                  
         S_Message "Setar cores da janela"
                   Me.BackColor = RGB(192, 223, 239)
                   With SSTabEmpresas
                        SetStyle .hwnd, cSolidColor
                        SetSolidColor .hwnd, RGB(192, 223, 239)
                        SSTabSubclass .hwnd
                        RedrawWindow .hwnd, ByVal 0&, ByVal 0&, &H1
                   End With
                   
                   Dim Controles As Control
                   For Each Controles In Me.Controls
                       If TypeOf Controles Is Frame Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is Label Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is mcroundbutton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is PictureBox Then Controles.BackColor = RGB(192, 223, 239)
                   Next
                   
                   'Botôes
                   Dim CountButton As Integer
                   For CountButton = 0 To mcroundbuttonMenu.Count - 1
                       mcroundbuttonMenu(CountButton).BackColor = RGB(192, 223, 239) ' RGB(218, 218, 186)
                   Next
                   txtCodigo.BackColor = RGB(192, 223, 239)
          Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_EmpresasEmails") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Cadastro_EmpresasContatos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Cadastro_Empresas") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("SysTemTabelaCbo_TipoContato") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewEmpresa = "Select * " & _
                                       "From Cadastro_Empresas " & _
                                       "Where ((Cadastro_Empresas.FlagExclusao)=False) " & _
                                       "Order By Cadastro_Empresas.Codigo"
                                       
                  Let SqlViewEmpresaContato = "Select * " & _
                                              "From Cadastro_EmpresasContatos " & _
                                              "Where ((Cadastro_EmpresasContatos.FlagExclusao)=False) " & _
                                              "Order By Cadastro_EmpresasContatos.Contato"
                                                
                  Let SqlViewEmpresaEmail = "Select * " & _
                                            "From Cadastro_EmpresasEmails " & _
                                            "Where ((Cadastro_EmpresasEmails.FlagExclusao)=False) " & _
                                            "Order By Cadastro_EmpresasEmails.Contato"
                                          
        S_Message "Abrindo o arquivo de Empresas..."
                  Set rstEmpresas = CreateObject("ADODB.RecordSet")
                  Set rstEmpresas.ActiveConnection = CnnConexao
                  rstEmpresas.Open SqlViewEmpresa, , adOpenKeyset, adCmdTable
                  
        S_Message "Abrindo o arquivo de Contatos da Empresas..."
                  Set rstEmpresasContato = CreateObject("ADODB.RecordSet")
                  Set rstEmpresasContato.ActiveConnection = CnnConexao
                  rstEmpresasContato.Open SqlViewEmpresaContato, , adOpenKeyset, adCmdTable
                  
        S_Message "Abrindo o arquivo de e-Mails da Empresas..."
                  Set rstEmpresasEmail = CreateObject("ADODB.RecordSet")
                  Set rstEmpresasEmail.ActiveConnection = CnnConexao
                  rstEmpresasEmail.Open SqlViewEmpresaEmail, , adOpenKeyset, adCmdTable
                   
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  SSTabEmpresas.Tab = 0
                  S_ShotCutKeyBaseboard rstEmpresas.AbsolutePosition, rstEmpresas.RecordCount, Me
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
        On Error Resume Next
        
        rstEmpresas.Close
        Set rstEmpresas = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\PDV.ini", "Windows", "LastWindows", Me.Name
        End If
        
        PDVRetaguarda.Menu_Empresas.Enabled = True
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
        LockButton True
End Sub

Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Cep", SSTabEmpresas.Tab) Then txtEndereco.SetFocus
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
        
        With SSTabEmpresas
            Select Case Index
                   Case 9: SToExit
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

Private Sub SSTabEmpresas_Click(PreviousTab As Integer)
        With SSTabEmpresas
            If .Tab > 0 And Not SSTabEmpresas.TabEnabled(.Tab) Then
               .Tab = 0
            End If
            
            Select Case .Tab
                   Case 0
                        mctopbannerTela.BannerCaption = "Cadastro de Empresas"
                        txtCodigo.SetFocus
                   Case 1
                        mctopbannerTela.BannerCaption = "Contatos da Empresa"
                        SListViewGradeContato
                        ComboTipoContato.SetFocus
                   Case 2
                        mctopbannerTela.BannerCaption = "e-Mails dos Contatos na Empresa"
                        SListViewGradeEmail
                        txtDestinatario.SetFocus
            End Select
        End With
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Empresa..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   With rstEmpresas
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Empresa=" & txtAutomatico.Text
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

Private Sub txtBairro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Bairro"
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

Private Sub txtCidade_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Cidade"
End Sub

Private Sub txtCnpj_Change()
        LockButton True
        mcroundbuttonFoto.Enabled = Len(txtCnpj.Text) > 0
End Sub

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Cnpj", SSTabEmpresas.Tab) Then
              With rstEmpresas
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

Private Sub txtCnpj_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Cnpj"
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With rstEmpresas
                  If Trim(txtCodigo.Text) <> vbNullString Then
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "Codigo=" & txtCodigo.Text
                     If Not .EOF Then SToLoad
                  End If
                  txtCnpj.SetFocus
           End With
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 58 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCodigo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Codigo"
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

Private Sub txtComplemento_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Complemento"
End Sub

Private Sub txtDestinatario_GotFocus()
        With txtDestinatario
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDestinatario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtEmail.SetFocus
        End If
End Sub

Private Sub txtDestinatario_LostFocus()
        txtDestinatario.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Email", 2) Then txtHomePage.SetFocus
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

Private Sub txtEndereco_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Endereco"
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
           If FEmpresa("Estado", SSTabEmpresas.Tab) Then txtObservacao.SetFocus
        End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstado_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Estado"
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
           If Trim(txtIDEmpresa.Text) = vbNullString Then
              S_Message "Procurando pela Fantasia..."
                       With rstEmpresas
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
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtHomePage_Change()
        LockButton True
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

Private Sub txtFantasia_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Fantasia"
End Sub

Private Sub txtIDEmpresa_Change()
        SCloseAbas (Trim(txtIDEmpresa.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_Change()
        LockButton True
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("InscricaoEstadual", SSTabEmpresas.Tab) Then txtNome.SetFocus
        End If
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoestadual_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Inscricaoestadual"
End Sub

Private Sub txtNome_Change()
        Me.Caption = "Cadastro de Empresas: " & txtCodigo.Text & " - " & txtNome.Text
        LockButton True
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Nome", SSTabEmpresas.Tab) Then
              If Trim(txtIDEmpresa.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstEmpresas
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

Private Sub txtNome_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Nome"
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
        If KeyAscii = vbKeyReturn Then
           txtComplemento.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNro_LostFocus()
        txtNro.BackColor = IniColorLostFocus
End Sub

Private Sub txtNro_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Numero"
End Sub

Private Sub txtObservacao_Change()
        LockButton True
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabEmpresas.Tab = SSTabEmpresas.Tab + 1
           SListViewGradeContato
           ComboTipoContato.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          SToolTipText "Observacao"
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
