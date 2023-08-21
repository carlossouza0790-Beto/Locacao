VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form CadastroAgencias 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Agencias"
   ClientHeight    =   5685
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10410
   Icon            =   "Cadastro_Agencias.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5685
   ScaleWidth      =   10410
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   240
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   77
      Top             =   3000
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSComctlLib.ListView ListViewAgencia 
      Height          =   4455
      Left            =   -10440
      TabIndex        =   76
      Top             =   840
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   7858
      View            =   3
      LabelEdit       =   1
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   14737632
      BorderStyle     =   1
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
   Begin MSComctlLib.ProgressBar proAgencia 
      Height          =   255
      Left            =   4200
      TabIndex        =   41
      Top             =   6120
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   9
      Left            =   2640
      Picture         =   "Cadastro_Agencias.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   40
      ToolTipText     =   "primeiro Registro"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   6
      Left            =   4440
      Picture         =   "Cadastro_Agencias.frx":074C
      Style           =   1  'Graphical
      TabIndex        =   39
      ToolTipText     =   "último Registro"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   7
      Left            =   3840
      Picture         =   "Cadastro_Agencias.frx":0B8E
      Style           =   1  'Graphical
      TabIndex        =   38
      ToolTipText     =   "próximo Registro"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   8
      Left            =   3240
      Picture         =   "Cadastro_Agencias.frx":0E98
      Style           =   1  'Graphical
      TabIndex        =   37
      ToolTipText     =   "Registro anterior."
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   1
      Left            =   7680
      Picture         =   "Cadastro_Agencias.frx":11A2
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Botão para Novo Registro"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   5
      Left            =   5280
      Picture         =   "Cadastro_Agencias.frx":1A6C
      Style           =   1  'Graphical
      TabIndex        =   35
      ToolTipText     =   "Botão para Impressão de Relatório"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   0
      Left            =   8280
      Picture         =   "Cadastro_Agencias.frx":420E
      Style           =   1  'Graphical
      TabIndex        =   34
      ToolTipText     =   "Botão para Sair"
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   4
      Left            =   5880
      Picture         =   "Cadastro_Agencias.frx":4650
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Botão para Pesquisar."
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   3
      Left            =   6480
      Picture         =   "Cadastro_Agencias.frx":495A
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Botão para Excluir."
      Top             =   6480
      Width           =   600
   End
   Begin VB.CommandButton butBotoes 
      BackColor       =   &H00C0C0C0&
      Height          =   600
      Index           =   2
      Left            =   7080
      Picture         =   "Cadastro_Agencias.frx":4D9C
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Botão para Gravar."
      Top             =   6480
      Width           =   600
   End
   Begin TabDlg.SSTab SSTabAgencia 
      Height          =   4455
      Left            =   0
      TabIndex        =   16
      Top             =   840
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   7858
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Agências"
      TabPicture(0)   =   "Cadastro_Agencias.frx":51DE
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameAgencias(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Contas"
      TabPicture(1)   =   "Cadastro_Agencias.frx":51FA
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameAgencias(1)"
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameAgencias 
         Caption         =   "Conta"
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
         Height          =   3855
         Index           =   1
         Left            =   -74880
         TabIndex        =   56
         Top             =   45
         Width           =   10100
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   6
            Left            =   9600
            Picture         =   "Cadastro_Agencias.frx":5216
            Style           =   1  'Graphical
            TabIndex        =   70
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtAutomaticoConta 
            BackColor       =   &H00000080&
            Height          =   300
            Left            =   5760
            MaxLength       =   12
            TabIndex        =   69
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtIDContas 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   5760
            MaxLength       =   12
            TabIndex        =   68
            Top             =   360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Frame FrameAgencias 
            Caption         =   "Conta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808000&
            Height          =   855
            Index           =   2
            Left            =   5760
            TabIndex        =   65
            Top             =   2640
            Width           =   2055
            Begin VB.OptionButton optConta 
               Caption         =   "C&omum"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Index           =   1
               Left            =   360
               TabIndex        =   67
               Top             =   480
               Width           =   1335
            End
            Begin VB.OptionButton optConta 
               Caption         =   "&Especial"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   0
               Left            =   360
               TabIndex        =   66
               Top             =   240
               Value           =   -1  'True
               Width           =   1215
            End
         End
         Begin VB.Frame FrameAgencias 
            Caption         =   "Tipo de Conta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808000&
            Height          =   855
            Index           =   3
            Left            =   7920
            TabIndex        =   62
            Top             =   2640
            Width           =   2055
            Begin VB.OptionButton optTipoConta 
               Caption         =   "Conta &Poupança"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   64
               Top             =   480
               Width           =   1815
            End
            Begin VB.OptionButton optTipoConta 
               Caption         =   "Conta Co&rrente"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   0
               Left            =   120
               TabIndex        =   63
               Top             =   240
               Value           =   -1  'True
               Width           =   1695
            End
         End
         Begin VB.TextBox txtNroConta 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7335
            MaxLength       =   12
            TabIndex        =   61
            Top             =   480
            Width           =   2295
         End
         Begin VB.TextBox txtLimite 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7335
            MaxLength       =   12
            TabIndex        =   60
            Top             =   840
            Width           =   2655
         End
         Begin VB.Frame FrameAgencias 
            Caption         =   "Controle de Cheque"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808000&
            Height          =   735
            Index           =   20
            Left            =   5760
            TabIndex        =   57
            Top             =   1680
            Width           =   4215
            Begin VB.TextBox txtControleCH 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3000
               MaxLength       =   10
               TabIndex        =   58
               Text            =   "00000000"
               Top             =   360
               Width           =   1095
            End
            Begin VB.Label LabelConfiguracoes 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Número de cheque a iniciar:"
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
               Left            =   390
               TabIndex        =   59
               ToolTipText     =   "Loop para verificar datas existente no movimento..."
               Top             =   360
               Width           =   2505
            End
         End
         Begin MSComctlLib.TreeView TreeViewContas 
            Height          =   3375
            Left            =   120
            TabIndex        =   71
            Top             =   360
            Width           =   5535
            _ExtentX        =   9763
            _ExtentY        =   5953
            _Version        =   393217
            Style           =   7
            Appearance      =   1
         End
         Begin rdActiveDate.ActiveDate actDataAbertura 
            Height          =   315
            Left            =   7320
            TabIndex        =   72
            Top             =   1200
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FontName        =   "MS Sans Serif"
            FontSize        =   8,25
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Data de Abertura:"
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
            Left            =   5760
            TabIndex        =   75
            Top             =   1200
            Width           =   1575
         End
         Begin VB.Image Image2 
            Height          =   480
            Left            =   5040
            Picture         =   "Cadastro_Agencias.frx":5300
            Top             =   360
            Width           =   480
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Conta:"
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
            Left            =   6660
            TabIndex        =   74
            Top             =   480
            Width           =   675
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Limite:"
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
            Left            =   6765
            TabIndex        =   73
            Top             =   840
            Width           =   570
         End
      End
      Begin VB.Frame FrameAgencias 
         Caption         =   "Agências"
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
         Height          =   3855
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   45
         Width           =   10110
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   5
            Left            =   9600
            Picture         =   "Cadastro_Agencias.frx":5BCA
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtRamal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   6600
            MaxLength       =   10
            TabIndex        =   12
            Top             =   3000
            Width           =   885
         End
         Begin VB.TextBox txtDDD 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   10
            TabIndex        =   11
            Top             =   2640
            Width           =   885
         End
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   4
            Left            =   9600
            Picture         =   "Cadastro_Agencias.frx":5CB4
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   1920
            Width           =   375
         End
         Begin VB.TextBox txtEstado 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   8880
            MaxLength       =   50
            TabIndex        =   9
            Top             =   1920
            Width           =   735
         End
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   3
            Left            =   7680
            Picture         =   "Cadastro_Agencias.frx":5D9E
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   1920
            Width           =   375
         End
         Begin VB.TextBox txtCidade 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   5520
            MaxLength       =   50
            TabIndex        =   8
            Top             =   1920
            Width           =   2175
         End
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   2
            Left            =   4320
            Picture         =   "Cadastro_Agencias.frx":5E88
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   1920
            Width           =   375
         End
         Begin VB.TextBox txtBairro 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   7
            Top             =   1920
            Width           =   2055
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
            TabIndex        =   47
            Top             =   2880
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   1
            Left            =   9600
            Picture         =   "Cadastro_Agencias.frx":5F72
            Style           =   1  'Graphical
            TabIndex        =   46
            Top             =   840
            Width           =   375
         End
         Begin VB.TextBox txtNomeAgencia 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   5760
            MaxLength       =   50
            TabIndex        =   2
            Top             =   840
            Width           =   3855
         End
         Begin VB.TextBox txtIDAgencia 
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
            Height          =   495
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   44
            ToolTipText     =   "Código de controle interno do sistema (Chave ID)"
            Top             =   3240
            Visible         =   0   'False
            Width           =   915
         End
         Begin SimpleCombo.Combo comNomeBanco 
            Height          =   315
            Left            =   2280
            TabIndex        =   0
            Top             =   480
            Width           =   7335
            _ExtentX        =   12938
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
         Begin VB.CommandButton butTables 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   0
            Left            =   3360
            Picture         =   "Cadastro_Agencias.frx":605C
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   1200
            Width           =   375
         End
         Begin MSMask.MaskEdBox masTelefone 
            Height          =   315
            Left            =   4200
            TabIndex        =   13
            Top             =   2640
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   9
            Mask            =   "####-####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox masCep 
            Height          =   315
            Left            =   2280
            TabIndex        =   3
            Top             =   1200
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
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
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   6
            Top             =   1560
            Width           =   7695
         End
         Begin VB.TextBox txtNumeroAgencia 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   10
            TabIndex        =   1
            Top             =   840
            Width           =   1575
         End
         Begin VB.TextBox txtGerente 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   10
            Top             =   2280
            Width           =   7695
         End
         Begin VB.TextBox txtEmail 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   15
            Top             =   3360
            Width           =   7665
         End
         Begin VB.TextBox txtNumero 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   9120
            MaxLength       =   10
            TabIndex        =   5
            Top             =   1200
            Width           =   825
         End
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   4
            Top             =   1200
            Width           =   3705
         End
         Begin MSMask.MaskEdBox masFax 
            Height          =   315
            Left            =   4200
            TabIndex        =   14
            Top             =   3000
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   9
            Mask            =   "####-####"
            PromptChar      =   "_"
         End
         Begin MSComctlLib.ImageList imaTree 
            Left            =   0
            Top             =   -360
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
                  Picture         =   "Cadastro_Agencias.frx":6146
                  Key             =   "iBanco"
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "Cadastro_Agencias.frx":6A22
                  Key             =   "iAgencia"
               EndProperty
            EndProperty
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Ramal:"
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
            Left            =   5820
            TabIndex        =   52
            Top             =   3000
            Width           =   645
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "DDD:"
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
            Index           =   12
            Left            =   1680
            TabIndex        =   51
            Top             =   2640
            Width           =   495
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Nome da Agência:"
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
            Left            =   3960
            TabIndex        =   45
            Top             =   840
            Width           =   1680
         End
         Begin VB.Image Image1 
            Height          =   480
            Left            =   120
            Picture         =   "Cadastro_Agencias.frx":6D46
            Top             =   240
            Width           =   480
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Left            =   870
            TabIndex        =   30
            Top             =   1560
            Width           =   1305
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Nome do Banco:"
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
            Left            =   660
            TabIndex        =   29
            Top             =   480
            Width           =   1515
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Numero da Agencia:"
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
            Left            =   45
            TabIndex        =   28
            Top             =   840
            Width           =   2130
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Gerente:"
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
            Left            =   1410
            TabIndex        =   27
            Top             =   2280
            Width           =   765
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Telefone:"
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
            Index           =   15
            Left            =   3240
            TabIndex        =   26
            Top             =   2640
            Width           =   855
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Fax:"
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
            Index           =   16
            Left            =   3690
            TabIndex        =   25
            Top             =   3000
            Width           =   375
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "E-mail:"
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
            Index           =   17
            Left            =   1560
            TabIndex        =   24
            Top             =   3360
            Width           =   615
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Index           =   9
            Left            =   8160
            TabIndex        =   23
            Top             =   1920
            Width           =   690
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Left            =   4800
            TabIndex        =   22
            Top             =   1920
            Width           =   705
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Index           =   7
            Left            =   1590
            TabIndex        =   21
            Top             =   1920
            Width           =   585
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Left            =   8640
            TabIndex        =   20
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Left            =   1755
            TabIndex        =   19
            Top             =   1200
            Width           =   420
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            Left            =   3765
            TabIndex        =   18
            Top             =   1200
            Width           =   930
         End
      End
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   54
      Top             =   5310
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Cadastro_Agencias.frx":7050
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Agência.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Cadastro_Agencias.frx":792C
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Agência.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Cadastro_Agencias.frx":9A68
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Agência.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Cadastro_Agencias.frx":9EC4
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar os campos para uma nova Agência.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1016C
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair do Cadastro de Agências.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Cadastro_Agencias.frx":105C0
            Object.ToolTipText     =   "Agência atual. / Quantidade de Agências."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8760
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":108DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":10D30
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":16FD8
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1742C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":19568
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":19E44
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1A298
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1A6EC
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1AB40
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":1AF94
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Cadastro_Agencias.frx":20BB8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   55
      Top             =   0
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   15
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para a primeira Agência. [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para a Agência anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próximo"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Agência.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Último"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para a última Agência.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Agências.  [F4]"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Agências.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Agência.  [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Agência.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Agência.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Grade"
            Key             =   "keyGrid"
            Object.ToolTipText     =   "Visualizar todas as Agências.  [F10]"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair do Cadastro de Agências.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin VB.Label labCodigo 
      Alignment       =   2  'Center
      Caption         =   "00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   43
      Top             =   6600
      Width           =   1095
   End
End
Attribute VB_Name = "CadastroAgencias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstAgencia As New ADODB.Recordset
'Dim rstContas As New ADODB.Recordset
'Dim rstBanco As New ADODB.Recordset
'
'Dim SqlViewAgencia As String
'Dim SqlViewContas As String
'Dim SqlViewBanco As String
'
'Dim Nos As Node
'Dim xBanco As String
'Dim xAgencia As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim lLoadOperadora As Boolean
'Dim LiAgenciaID As ListItem
'
'Private Sub SSearchIDGrid()
'        Dim Criterio As String
'
'        Let Criterio = "ID_Agencia=" & Trim(Mid$((ListViewAgencia.SelectedItem.Key), 4, Len(ListViewAgencia.SelectedItem.Key) - 3))
'
'        With rstAgencia
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then
'                  SToLoad SSTabAgencia.Tab
'                  ListViewAgencia.Visible = False
'               End If
'        End With
'End Sub
'
'Private Sub SToGrid()
'          SListViewAgencia
'          With ListViewAgencia
'                 .Visible = Not .Visible
'                 If .Visible Then
'                    .SetFocus
'                    SendKeys "{Down}"
'                 Else
'                     comNomeBanco.SetFocus
'                 End If
'          End With
'End Sub
'
'Private Sub SListViewAgencia()
'        Dim CountForBar As Long
'
'        ''on error GoTo err_SListViewAgencia
'
'        S_Message "Cria o cabecalho..."
'                        With ListViewAgencia
'                               .ColumnHeaders.Clear
'                               .ListItems.Clear
'                               .ColumnHeaders.Add , , "ID", 0
'                               .ColumnHeaders.Add , , "Nro da Agência", 2000, lvwColumnRight
'                               .ColumnHeaders.Add , , "Nome", 4000, lvwColumnLeft
'                               .ColumnHeaders.Add , , "DDD", 800, lvwColumnRight
'                               .ColumnHeaders.Add , , "Telefone", 1300, lvwColumnRight
'                        End With
'
'        S_Message "Carga de registro..."
'                       With rstAgencia
'                              If .RecordCount > 0 Then .MoveLast: .MoveFirst
'                              Do While Not .EOF
'                                          Let CountForBar = CountForBar + 1
'                                          Set LiAgenciaID = ListViewAgencia.ListItems.Add(, "ID" & Str(!ID_Agencia), rstAgencia!ID_Agencia)
'                                          LiAgenciaID.SubItems(1) = IIf(IsNull(!NroAgencia), vbNullString, !NroAgencia)
'                                          LiAgenciaID.SubItems(2) = IIf(IsNull(!Agencia), vbNullString, !Agencia)
'                                          LiAgenciaID.SubItems(3) = IIf(IsNull(!DDD), vbNullString, !DDD)
'                                          LiAgenciaID.SubItems(4) = IIf(IsNull(!Telefone), vbNullString, !Telefone)
'
'                                          .MoveNext
'                              Loop
'                              If .RecordCount > 0 Then .MoveFirst
'                      End With
'
'          S_ListViewColor Me, ListViewAgencia, PictureBg
'          'ListViewAgencia.SetFocus
'
'err_SListViewAgencia:
'        S_EndOFMessage
'End Sub
'
'Private Sub SPosicionamento(argAba As Integer)
'          With IIf(argAba = 1, rstContas, rstAgencia)
'                 If IniPositioningFirstRegister Then
'                    If .RecordCount > 0 Then .MoveFirst: SToLoad argAba
'                 ElseIf IniPositioningLastRegister Then
'                         If .RecordCount > 0 Then .MoveLast: SToLoad argAba
'                  Else
'                      SToNew argAba
'                End If
'          End With
'End Sub
'
'Private Sub SOpenTable(argAba As Integer, argView As String, argFlag As Boolean)
'          ''on error GoTo ErrSOpenTabe
'
'          Select Case argAba
'                   Case 0
'                          If argFlag Then rstAgencia.Close
'                          Set rstAgencia = CreateObject("ADODB.RecordSet")
'                          Set rstAgencia.ActiveConnection = CnnConexao
'                          rstAgencia.Open SqlViewAgencia, , adOpenKeyset, adCmdTable
'                   Case 1
'                          If argFlag Then rstContas.Close
'                          Set rstContas = CreateObject("ADODB.RecordSet")
'                          Set rstContas.ActiveConnection = CnnConexao
'                          rstContas.Open SqlViewAgencia, , adOpenKeyset, adCmdTable
'           End Select
'
'ErrSOpenTabel:
'End Sub
'
'Private Sub SToKeyPress()
'          Select Case LCase(Screen.ActiveControl.Name)
'                   Case "txtnomeagencia": butTables(1).Value = True
'                   Case "mascep": butTables(0).Value = True
'                   Case "txtbairro": butTables(2).Value = True
'                   Case "txtcidade": butTables(3).Value = True
'                   Case "txtestado": butTables(4).Value = True
'                   Case "comnomebanco": butTables(5).Value = True
'                   Case "txtnroconta": butTables(6).Value = True
'          End Select
'End Sub
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SToLastRegister(argAba As Integer)
'         if F_MoveRegister( IIf(argAba = 1, rstContas, rstAgencia), MOVE_LAST, Me
'        SToLoad argAba
'End Sub
'
'Private Sub SToNextRegister(argAba As Integer)
'         if F_MoveRegister( IIf(argAba = 1, rstContas, rstAgencia), MOVE_NEXT, Me
'        SToLoad argAba
'End Sub
'
'Private Sub SToPreviousRegister(argAba As Integer)
'         if F_MoveRegister( IIf(argAba = 1, rstContas, rstAgencia), MOVE_PREVIOUS, Me
'        SToLoad argAba
'End Sub
'
'Private Sub SToFirstRegister(argAba As Integer)
'         if F_MoveRegister( IIf(argAba = 1, rstContas, rstAgencia), MOVE_FIRST, Me
'        SToLoad argAba
'End Sub
'
'Private Sub SNos()
'       ''on error GoTo errSNos
'
'        Dim xAgencia As String
'        Dim xContas As String
'
'        S_Message "Carregando a árvore..."
'                        With TreeViewContas
'                               .Nodes.Clear
'                               Set .ImageList = imaTree
'                               Set Nos = .Nodes.Add(, , "Raiz", "Agências/Contas")
'                               .Sorted = True
'                        End With
'
'                        With rstAgencia
'                               If .RecordCount > 0 Then
'                                  .MoveLast
'                                  .MoveFirst
'                                  Do While Not .EOF
'                                             xAgencia = "Root" & CStr(!ID_Agencia)
'                                             TreeViewContas.Nodes.Add "Raiz", tvwChild, xAgencia, !NroAgencia & "-" & !Agencia
'                                             .MoveNext
'                                             TreeViewContas.Sorted = True
'                                   Loop
'                               End If
'                       End With
'
'                       With rstContas
'                             If .RecordCount > 0 Then
'                                .MoveLast
'                                .MoveFirst
'                                Do While Not .EOF
'                                            xContas = "Root" & CStr(!ID_Agencia)
'                                            TreeViewContas.Nodes.Add xContas, tvwChild, , "Nro Conta: " & !NumeroConta
'                                            .MoveNext
'                                Loop
'                             End If
'                        End With
'                        Nos.Expanded = True
'
'        S_EndOFMessage
'        Exit Sub
'
'errSNos:
'End Sub
'
'Private Sub SToReport()
'          ReDim pToReportOption(0 To 1, 0 To 1)
'          pToReportOption(0, 0) = "Agencia": pToReportOption(0, 1) = 1
'          pToReportOption(1, 0) = "Conta": pToReportOption(0, 1) = 1
'          S_Reports "Lis_Agencia", "Cadastro_Agencia", cOpcaoInDireta, IIf(Trim(txtIDAgencia.Text) = vbNullString, 0, txtIDAgencia.Text)
'End Sub
'
'Private Sub SToSearch(argAba As Integer)
'          Select Case argAba
'                   Case 0: pToSearchGenerality(1) = "Cadastro_Agencias"
'                   Case 1: pToSearchGenerality(1) = "Cadastro_AgenciasContas"
'          End Select
'          pToSearchGenerality(2) = Me.Name
'          pToSearchGenerality(3) = "Yes"
'
'          ToolsSearch.Show
'
'          S_EndOFMessage
'End Sub
'
'Private Sub SToExclude(argAba As Integer)
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToExclude
'        End If
'
'          Select Case argAba
'                   Case 0
'                            If Trim(txtIDAgencia.Text) = vbNullString Then
'                               S_ErroBox "Sem Agencia ativa...", _
'                                         "Para poder excluir é necessário que a agência esteja ativa em tela.", _
'                                         "Exclusão cancelada..."
'                                GoTo GoSToExcluse
'                            End If
'
'                            If MsgBox("Deseja realmente Excluir esta Agência ?", _
'                                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'                            S_Message "Excluindo registro..."
'                                            If F_ExcludeRegister("Cadastro_Agencias", txtIDAgencia.Text, "Agencia") Then
'                                               MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                                               SToNew argAba
'                                            Else
'                                               MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                                            End If
'                                            SOpenTable "Cadastro_Clientes", SqlViewAgencia, True
'                   Case 1
'                            If Trim(txtIDContas.Text) = vbNullString Then
'                               S_ErroBox "Sem Conta ativa...", _
'                                             "Para poder excluir é necessário que a conta esteja ativa em tela.", _
'                                             "Exclusão cancelada..."
'                               GoTo GoSToExcluse
'                            End If
'
'                            If MsgBox("Deseja realmente Excluir esta Agência ?", _
'                                          vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                         "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'                            S_Message "Excluindo registro..."
'                                            If F_ExcludeRegister("Cadastro_AgenciasContas", txtIDContas.Text, "Conta") Then
'                                               MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                                               SToNew argAba
'                                            Else
'                                               MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                                            End If
'                                            SOpenTable "Cadastro_Clientes", SqlViewAgencia, True
'           End Select
'
'GoSToExcluse:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToExclude:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToSave(argAba As Integer)
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'        Select Case argAba
'                  Case 1
'                        S_Message "Gravando fisicamente informação..."
'                                        If Not FAgencia("Conta", SSTabAgencia.Tab) Then Exit Sub
'
'                        S_Message "Gravando..."
'                                        With rstContas
'                                               If Trim(txtIDContas.Text) = vbNullString Then
'                                                  .AddNew
'                                               Else
'                                                   If .RecordCount > 0 Then .MoveFirst
'                                                   .Find "ID_Conta=" & txtIDContas.Text
'                                                   If Not .EOF Then
'                                                      If MsgBox("Conta já existe, Deseja altera-la ?", _
'                                                                    vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                                                    "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                                   Else
'                                                       .AddNew
'                                                   End If
'                                               End If
'
'                                               !ID_Agencia = txtIDAgencia.Text
'                                               !NumeroConta = IIf(Trim(txtNroConta.Text) = vbNullString, Null, txtNroConta.Text)
'                                               !Limite = CDbl(IIf(Trim(txtLimite.Text) = vbNullString, "0", txtLimite.Text))
'                                               !DataAbertura = IIf(Trim(actDataAbertura.Text) = vbNullString, Null, actDataAbertura.Text)
'                                               !ChequeInicial = IIf(Trim(txtControleCH.Text) = vbNullString, Null, txtControleCH.Text)
'                                               !FlagEspecial = optConta(0).Value
'                                               !FlagTipo = optTipoConta(0).Value
'                                               If IsNull(!DataCadastro) Then !DataCadastro = Date
'                                               .Update
'
'                                               SPosicionamento argAba
'                                        End With
'                  Case 0
'                        S_Message "Gravando fisicamente informação..."
'                                        If Not FAgencia("NomeBanco", SSTabAgencia.Tab) Then Exit Sub
'                                        If Not FAgencia("NroAgencia", SSTabAgencia.Tab) Then Exit Sub
'                                        If Not FAgencia("NomeAgencia", SSTabAgencia.Tab) Then Exit Sub
'                                        If Not FAgencia("DDD", SSTabAgencia.Tab) Then Exit Sub
'                                        If Not FAgencia("Email", SSTabAgencia.Tab) Then Exit Sub
'
'                        S_Message "Gravando..."
'                                        With rstAgencia
'                                               If Trim(txtIDAgencia.Text) = vbNullString Then
'                                                  .AddNew
'                                               Else
'                                                   If .RecordCount > 0 Then .MoveFirst
'                                                   .Find "ID_Agencia=" & txtIDAgencia.Text
'                                                   If Not .EOF Then
'                                                      If MsgBox("Agência já existe, Deseja altera-la ?", _
'                                                                    vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                                                                    "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                                   Else
'                                                       .AddNew
'                                                   End If
'                                               End If
'
'                                               !ID_Banco = comNomeBanco.ID
'                                               !NroAgencia = IIf(Trim(txtNumeroAgencia.Text) = vbNullString, Null, txtNumeroAgencia.Text)
'                                               !Agencia = IIf(Trim(txtNomeAgencia.Text) = vbNullString, Null, txtNomeAgencia.Text)
'                                               !Cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
'                                               !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
'                                               !Numero = IIf(Trim(txtNumero.Text) = vbNullString, Null, txtNumero.Text)
'                                               !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
'                                               !Bairro = IIf(Trim(txtBairro.Text) = vbNullString, Null, txtBairro.Text)
'                                               !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
'                                               !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
'                                               !Gerente = IIf(Trim(txtGerente.Text) = vbNullString, Null, txtGerente.Text)
'                                               !DDD = IIf(Trim(txtDDD.Text) = vbNullString, Null, txtDDD.Text)
'                                               !Telefone = IIf(Trim(masTelefone.Text) = vbNullString, Null, masTelefone.Text)
'                                               !Ramal = IIf(Trim(txtRamal.Text) = vbNullString, Null, txtRamal.Text)
'                                               !Fax = IIf(Trim(MasFax.Text) = vbNullString, Null, MasFax.Text)
'                                               !Email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
'                                               If IsNull(!DataCadastro) Then !DataCadastro = Date
'                                               .Update
'                                               txtIDAgencia.Text = !ID_Agencia
'
'                                               SSTabAgencia.Tab = SSTabAgencia.Tab + 1
'                                               txtNroConta.SetFocus
'                                        End With
'        End Select
'
'GoSToSave:
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        SSTabAgencia.Tab = 0
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToSave:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToSave", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToNew(argAba As Integer)
'           Dim Controles As Control
'
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'              'on error GoTo errGoSToNew
'           End If
'
'           Select Case argAba
'                     Case 1
'                            txtNroConta.Text = vbNullString
'                            txtLimite.Text = vbNullString
'                            actDataAbertura.Text = vbNullString
'                            txtControleCH.Text = "000000"
'                            optConta(0).Value = True
'                            optTipoConta(0).Value = True
'
'                            txtNroConta.SetFocus
'                     Case 0
'                            S_Message "Limpando campos para nova entrada..."
'                                            For Each Controles In Me.Controls
'                                                 If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
'                                            Next
'                                            comNomeBanco.ID = 0
'                                            MasCep.Text = cMaskCepText
'                                            masTelefone.Text = cMaskPhoneText
'                                            MasFax.Text = cMaskPhoneText
'
'                           comNomeBanco.SetFocus
'         End Select
'
'         lSave = False: S_Buttom "IO", lSave, Me
'         S_ShotCutKey IniToShowShortcutKeyboardKeys, rstAgencia.AbsolutePosition, rstAgencia.RecordCount, Me
'         S_EndOFMessage
'         Exit Sub
'
'errGoSToNew:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToNew", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToLoad(argAba As Integer)
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToLoad
'        End If
'
'        SToNew argAba
'
'          Select Case argAba
'                    Case 1
'                          With rstContas
'                                 If .RecordCount = 0 Then
'                                    S_ErroBox "Arquivo Vazio...", _
'                                                  "A Tabela de Dados de Contas está vazia.  Utilize a opção incluir.", _
'                                                  "Navegação em Arquivo..."
'                                    GoTo GoSToLoad
'                                 End If
'
'                                 If .BOF And .EOF Then GoTo GoSToLoad
'
'                                S_Message "Carrendo do banco de dados..."
'                                                If Not IsNull(!ID_Conta) Then txtIDContas.Text = !ID_Conta
'                                                If Not IsNull(!NumeroConta) Then txtNroConta.Text = !NumeroConta
'                                                If Not IsNull(!Limite) Then txtLimite.Text = CDbl(!Limite)
'                                                If Not IsNull(!DataAbertura) Then actDataAbertura.Text = !DataAbertura
'                                                If Not IsNull(!ChequeInicial) Then txtControleCH.Text = !ChequeInicial
'                                                optConta(0).Value = !FlagEspecial
'                                                optTipoConta(0).Value = !FlagTipo
'                        End With
'                    Case 0
'                          With rstAgencia
'                                 If .RecordCount = 0 Then
'                                    S_ErroBox "Arquivo Vazio...", _
'                                                  "A Tabela de Dados de Agências está vazia.  Utilize a opção incluir.", _
'                                                  "Navegação em Arquivo..."
'                                    GoTo GoSToLoad
'                                 End If
'
'                                 If .BOF And .EOF Then GoTo GoSToLoad
'
'                                S_Message "Carrendo do banco de dados..."
'                                                If Not IsNull(!ID_Agencia) Then txtIDAgencia.Text = !ID_Agencia
'                                                If Not IsNull(!ID_Banco) Then comNomeBanco.ID = !ID_Banco
'                                                If Not IsNull(!NroAgencia) Then txtNumeroAgencia.Text = !NroAgencia
'                                                If Not IsNull(!Agencia) Then txtNomeAgencia.Text = !Agencia
'                                                If Not IsNull(!Cep) Then MasCep.Mask = vbNullString: MasCep.Text = Format(!Cep, "@@@@@@@@")
'                                                If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
'                                                If Not IsNull(!Numero) Then txtNumero.Text = !Numero
'                                                If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
'                                                If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
'                                                If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
'                                                If Not IsNull(!Estado) Then txtEstado.Text = !Estado
'                                                If Not IsNull(!Gerente) Then txtGerente.Text = !Gerente
'                                                If Not IsNull(!DDD) Then txtDDD.Text = !DDD
'                                                If Not IsNull(!Telefone) Then masTelefone.Text = Format(!Telefone, cMaskPhoneText)
'                                                If Not IsNull(!Ramal) Then txtRamal.Text = !Ramal
'                                                If Not IsNull(!Fax) Then MasFax.Text = Format(!Fax, cMaskPhoneText)
'                                                If Not IsNull(!Email) Then txtEmail.Text = !Email
'
'                                                S_ShotCutKey IniToShowShortcutKeyboardKeys, .AbsolutePosition, .RecordCount, Me
'                        End With
'        End Select
'
'GoSToLoad:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToLoad:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Function FAgencia(Campo As String, Aba As Integer)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        SSTabAgencia.Tab = Aba
'        Select Case Campo
'               Case "Conta"
'                    If Trim(txtNroConta.Text) = vbNullString Then
'                       S_ErroBox "NÚMERO DA CONTA vazia...", _
'                                     "Informe um número de conta valido.", _
'                                     "Validações de Campos - Número da Conta"
'                        Flag = False
'                    End If
'               Case "Estado"
'                    If Trim(txtEstado.Text) <> vbNullString Then
'                       Flag = is_States(txtEstado.Text)
'                    End If
'               Case "NomeBanco"
'                    If Trim(comNomeBanco.Text) = vbNullString Then
'                       S_ErroBox "O Campo Vazio.", _
'                                 "O Nome do Banco não pode ficar vazio...", _
'                                 "Validação de Campo..."
'                       Flag = False
'                    End If
'               Case "NroAgencia"
'                    If Trim(txtNumeroAgencia.Text) = vbNullString Then
'                       S_ErroBox "O Campo Vazio.", _
'                                 "O Campo Numero da Agencia não pode ficar vazio.", _
'                                 "Validação de Campo"
'                       Flag = False
'                    End If
'               Case "NomeAgencia"
'                    If Trim(txtNomeAgencia.Text) = vbNullString Then
'                       S_ErroBox "O Campo Vazio.", _
'                                 "O Campo Nome da Agência não pode ficar vazia...", _
'                                 "Validação de Campo"
'                       Flag = False
'                    End If
'               Case "Email"
'                    If Trim(txtEmail.Text) <> vbNullString Then
'                       If Not Is_Email(txtEmail.Text) Then
'                          S_ErroBox "Caracter que compõem o e-mail está incorreto", _
'                                    "Foi localizado na sentença do e-mail algum caracter que não corresponde a forma padrão do e-mail.  Verifique a escrita do e-mail.", _
'                                    "Validações de Campos"
'                          Flag = False
'                       End If
'                    End If
'               Case "Cep"
'                    If MasCep.Text <> "_____-___" Then
'                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
'                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
'                                    "Este campo é composto somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
'                                    "Validação de Campos "
'                          Flag = False
'                       Else
'                          If IniRegisterResearchCep Then
'                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
'                          End If
'                       End If
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case Campo
'                  Case "Conta": txtNroConta.SetFocus
'                  Case "Estado": txtEstado.SetFocus
'                  Case "NomeBanco": comNomeBanco.SetFocus
'                  Case "NroAgencia": txtNumeroAgencia.SetFocus
'                  Case "NomeAgencia": txtNomeAgencia.SetFocus
'                  Case "Email": txtEmail.SetFocus
'                  Case "Cep": MasCep.SetFocus
'           End Select
'        End If
'
'        FAgencia = Flag
'End Function
'
'Private Sub actDataAbertura_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub actDataAbertura_GotFocus()
'        actDataAbertura.SelLength = Len(actDataAbertura.Text)
'        actDataAbertura.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub actDataAbertura_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtControleCH.SetFocus
'End Sub
'
'Private Sub actDataAbertura_LostFocus()
'        actDataAbertura.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub butTables_Click(Index As Integer)
'        Select Case Index
'               Case 0 '
'                       pToSearchGenerality(1) = "Busca_TabelaCep"
'                       pToSearchGenerality(3) = "Cep"
'                       pToSearchGenerality(4) = MasCep.Text
'                       pToSearchGenerality(5) = 0
'               Case 1 '
'                       pToSearchGenerality(1) = "Busca_Agencia"
'                       pToSearchGenerality(3) = "Agencia"
'                       pToSearchGenerality(4) = txtNomeAgencia.Text
'                       pToSearchGenerality(5) = 0
'               Case 2 '
'                       pToSearchGenerality(1) = "Busca_TabelaBairro"
'                       pToSearchGenerality(3) = "Bairro"
'                       pToSearchGenerality(4) = txtBairro.Text
'                       pToSearchGenerality(5) = 0
'               Case 3 '
'                       pToSearchGenerality(1) = "Busca_TabelaCidade"
'                       pToSearchGenerality(3) = "Cidade"
'                       pToSearchGenerality(4) = txtCidade.Text
'                       pToSearchGenerality(5) = 0
'               Case 4 '
'                       pToSearchGenerality(1) = "Busca_TabelaEstado"
'                       pToSearchGenerality(3) = "Estado"
'                       pToSearchGenerality(4) = txtEstado.Text
'                       pToSearchGenerality(5) = 0
'               Case 5 '
'                       pToSearchGenerality(1) = "Busca_Banco"
'                       pToSearchGenerality(3) = "Banco"
'                       pToSearchGenerality(4) = comNomeBanco.Text
'                       pToSearchGenerality(5) = 0
'               Case 6 '
'                       pToSearchGenerality(1) = "Busca_Conta"
'                       pToSearchGenerality(3) = "Conta"
'                       pToSearchGenerality(4) = txtNroConta.Text
'                       pToSearchGenerality(5) = txtIDAgencia.Text
'        End Select
'        pToSearchGenerality(2) = Me.Name
'
'        ToolsSearchSimples.Show
'End Sub
'
'Private Sub comNomeBanco_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtNumeroAgencia.SetFocus
'End Sub
'
'Private Sub comOperadora_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub comOperadora_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then masTelefone.SetFocus
'End Sub
'
'Private Sub Form_KeyPress(KeyAscii As Integer)
'        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
'        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
'        Let lSave = True
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        If IniRegisterSuportShortcutKey Then
'           Select Case KeyCode
'                    Case vbKeyF3: SToKeyPress
'                    Case vbKeyF4: SToReport
'                    Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch SSTabAgencia.Tab
'                    Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude SSTabAgencia.Tab
'                    Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave SSTabAgencia.Tab
'                    Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew SSTabAgencia.Tab
'                    Case vbKeyF10: If IniToShowGridMain And rstAgencia.RecordCount > 0 Then SToGrid
'                    Case vbKeyHome: If Shift = 1 Then SToNextRegister SSTabAgencia.Tab
'                    Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister SSTabAgencia.Tab
'                    Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister SSTabAgencia.Tab
'                    Case vbKeyPageDown: If Shift = 1 Then SToLastRegister SSTabAgencia.Tab
'                    Case vbKeyEscape: SToExit
'                    Case vbKeyControl
'                           If Trim(txtIDAgencia.Text) <> vbNullString Then SSTabAgencia.Tab = Choose(SSTabAgencia.Tab + 1, 1, 0)
'           End Select
'        End If
'End Sub
'
'Private Sub Form_Load()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoForm_Load
'        End If
'
'        S_Message "Inicionando janela de Agencias..."
'                        S_CentralizaWin HBSLoc, CadastroAgencias, 800
'                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                        Me.ScaleMode = vbTwips
'                        Show
'
'        S_Message "Verificando se existe arquivo..."
'                        lResearchTables = F_ResearchTables("Cadastro_Agencias")
'                        If Not lResearchTables Then
'                           S_ErroBox "Tabela não existe...", _
'                                         "A tabela Agencia não existe no banco de dados atual...", _
'                                         "Verificação de Tabelas..."
'
'                           S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                           SSTabAgencia.Enabled = lResearchTables
'                           Exit Sub
'                        End If
'
'                        lResearchTables = F_ResearchTables("Cadastro_Bancos")
'                        If Not lResearchTables Then
'                           S_ErroBox "Tabela não existe...", _
'                                         "A tabela Bancos não existe no banco de dados atual...", _
'                                         "Verificação de Tabelas..."
'                           S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, lResearchTables
'                           SSTabAgencia.Enabled = lResearchTables
'                           Exit Sub
'                        End If
'
'        S_Message "Estabelecendo conexão com o servidor de dados..."
'                        Let SqlViewAgencia = "Select * " & _
'                                                    "From Cadastro_Agencias " & _
'                                                    "Where ((Cadastro_Agencias.FlagExclusao)=False) " & _
'                                                    "Order By Cadastro_Agencias.NroAgencia"
'                        Let SqlViewContas = "Select * " & _
'                                                    "From Cadastro_AgenciasContas " & _
'                                                    "Where ((Cadastro_AgenciasContas.FlagExclusao)=False) " & _
'                                                    "Order By Cadastro_AgenciasContas.NumeroConta"
'
'                        If IniToShowComboCode Then
'                           Let SqlViewBanco = "SP_Bancos"
'                        Else
'                           Let SqlViewBanco = "SP_Bancos"
'                        End If
'
'        S_Message "Abrindo a tabela de agência..."
'                        Set rstAgencia = CreateObject("ADODB.RecordSet")
'                        Set rstAgencia.ActiveConnection = CnnConexao
'                        rstAgencia.Open SqlViewAgencia, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo a tabela de Contas..."
'                        Set rstContas = CreateObject("ADODB.RecordSet")
'                        Set rstContas.ActiveConnection = CnnConexao
'                        rstContas.Open SqlViewContas, , adOpenKeyset, adCmdTable
'        S_Message "Abrindo a tabela de bancos..."
'                        Set rstBanco = CreateObject("ADODB.RecordSet")
'                        Set rstBanco.ActiveConnection = CnnConexao
'                       rstBanco.Open SqlViewBanco, , adOpenKeyset, adCmdTable
'
'        S_Message "Carregando Combo de Bancos..."
'                       With rstBanco
'                              If .RecordCount = 0 Then
'                                 comNomeBanco.DataArray = Empty
'                              Else
'                                 .MoveFirst
'                                 comNomeBanco.DataArray = .GetRows(.RecordCount)
'                              End If
'                              comNomeBanco.Enabled = .RecordCount > 0
'                       End With
'
'        S_Message "Criando árvores de Bancos/Agencia..."
'                        With TreeViewContas
'                               .Nodes.Clear
'                               Set .ImageList = imaTree
'                               Set Nos = .Nodes.Add(, , "Raiz", "Agências e Contas")
'                              .Sorted = True
'                        End With
'
'        S_Message "Configuraçao local..."
'                        SSTabAgencia.Tab = 0
'                        SSTabAgencia.TabEnabled(1) = False
'                        If IniRegisterSuportShortcutKey Then
'                           If Not StatusBarShotCut.Visible Then Me.Height = Me.Height + StatusBarShotCut.Height
'                        Else
'                            Me.Height = Me.Height - StatusBarShotCut.Height
'                        End If
'                        StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
'                        S_ShotCutKey IniToShowShortcutKeyboardKeys, rstAgencia.AbsolutePosition, rstAgencia.RecordCount, Me
'                        Let lSave = False: S_Buttom "IO", lSave, Me
'                        butTables(0).Enabled = IniRegisterResearchCep
'                        ToolBarMenu.Buttons(14).Visible = IniToShowGridMain
'
'        S_Message "Carregar grade"
'                   If IniToShowGridMain And rstAgencia.RecordCount > 0 Then
'                      With ListViewAgencia
'                            .Left = SSTabAgencia.Left: .Top = 840: .Width = SSTabAgencia.Width
'                      End With
'                      SListViewAgencia
'                   End If
'
'        SPosicionamento SSTabAgencia.Tab
'        S_EndOFMessage
'
'        Exit Sub
'
'errGoForm_Load:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'        'on error Resume Next
'
'        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'        If IniRegisterFieldLast Or lSave Then SToSave SSTabAgencia.Tab
'
'        rstAgencia.Close
'        Set rstAgencia = Nothing
'        rstBanco.Close
'        Set rstBanco = Nothing
'        rstContas.Close
'        Set rstContas = Nothing
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewAgencia_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewAgencia, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewAgencia_DblClick()
'           SSearchIDGrid
'End Sub
'
'Private Sub ListViewAgencia_KeyPress(KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then SSearchIDGrid
'End Sub
'
'Private Sub masCep_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub masCep_GotFocus()
'        MasCep.SelLength = MasCep.MaxLength
'        MasCep.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub masCep_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FAgencia("Cep", SSTabAgencia.Tab) Then txtEndereco.SetFocus
'        End If
'End Sub
'
'Private Sub masCep_LostFocus()
'        MasCep.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub masFax_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub masFax_GotFocus()
'        MasFax.SelLength = MasFax.MaxLength
'        MasFax.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub masFax_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtRamal.SetFocus
'End Sub
'
'Private Sub masFax_LostFocus()
'        MasFax.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub masTelefone_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub masTelefone_GotFocus()
'        masTelefone.SelLength = masTelefone.MaxLength
'        masTelefone.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub masTelefone_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then MasFax.SetFocus
'End Sub
'
'Private Sub masTelefone_LostFocus()
'        masTelefone.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub optConta_KeyPress(Index As Integer, KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then optTipoConta(0).SetFocus
'End Sub
'
'Private Sub optTipoConta_KeyPress(Index As Integer, KeyAscii As Integer)
'          If KeyAscii = vbKeyReturn Then
'             If IniRegisterFieldLast Then SToSave SSTabAgencia.Tab
'          End If
'End Sub
'
'Private Sub SSTabAgencia_Click(PreviousTab As Integer)
'        Select Case SSTabAgencia.Tab
'                  Case 1
'                         SNos
'                         txtNroConta.SetFocus
'                  Case 0
'                         comNomeBanco.SetFocus
'         End Select
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyGrid": SToGrid
'               Case "keyNew": SToNew SSTabAgencia.Tab
'               Case "keySave": SToSave SSTabAgencia.Tab
'               Case "keyExclude": SToExclude SSTabAgencia.Tab
'               Case "keySearch": SToSearch SSTabAgencia.Tab
'               Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister SSTabAgencia.Tab
'               Case "keyNext": SToNextRegister SSTabAgencia.Tab
'               Case "keyPrevious": SToPreviousRegister SSTabAgencia.Tab
'               Case "keyFirst": SToFirstRegister SSTabAgencia.Tab
'        End Select
'End Sub
'
'Private Sub TreeViewContas_DblClick()
'          With rstContas
'                 If .RecordCount > 0 Then .MoveFirst
'
'                 .Find "NumeroConta='" & Trim(Right$(TreeViewContas.SelectedItem.Text, Len(TreeViewContas.SelectedItem.Text) - InStr(1, TreeViewContas.SelectedItem.Text, ":"))) & "'"
'                 If Not .EOF Then SToLoad SSTabAgencia.Tab
'           End With
'End Sub
'
'Private Sub txtAutomatico_Change()
'        If Trim(txtAutomatico.Text) <> vbNullString Then
'           With rstAgencia
'                  If .RecordCount > 0 Then .MoveFirst
'                  .Find "ID_Agencia=" & txtAutomatico.Text
'                  If Not .EOF Then SToLoad SSTabAgencia.Tab
'            End With
'        End If
'End Sub
'
'Private Sub txtAutomaticoConta_Change()
'        S_Message "Ativando auto busca pelo ID da Conta..."
'                        If Trim(txtAutomaticoConta.Text) <> vbNullString Then
'                           With rstContas
'                                  If .RecordCount > 0 Then .MoveFirst
'                                  .Find "ID_Conta=" & txtAutomaticoConta.Text
'                                  If Not .EOF Then SToLoad SSTabAgencia.Tab
'                           End With
'                        End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtBairro_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtBairro_GotFocus()
'        txtBairro.SelLength = txtBairro.MaxLength
'        txtBairro.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtBairro_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtCidade.SetFocus
'End Sub
'
'Private Sub txtBairro_LostFocus()
'        txtBairro.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtCidade_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtCidade_GotFocus()
'        txtCidade.SelLength = txtCidade.MaxLength
'        txtCidade.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtCidade_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtEstado.SetFocus
'End Sub
'
'Private Sub txtCidade_LostFocus()
'        txtCidade.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtCodigoCedente_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtComplemento_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtComplemento_GotFocus()
'        txtComplemento.SelLength = txtComplemento.MaxLength
'        txtComplemento.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
'End Sub
'
'Private Sub txtComplemento_LostFocus()
'        txtComplemento.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtControleCH_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtControleCH_GotFocus()
'        txtControleCH.SelLength = txtControleCH.MaxLength
'        txtControleCH.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtControleCH_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           optConta(0).SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtDDD_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDDD_GotFocus()
'        txtDDD.SelLength = txtDDD.MaxLength
'        txtDDD.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtDDD_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           masTelefone.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtDDD_LostFocus()
'        txtDDD.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtEmail_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtEmail_GotFocus()
'        txtEmail.SelLength = txtEmail.MaxLength
'        txtEmail.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtEmail_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FAgencia("Email", SSTabAgencia.Tab) Then
'              If IniRegisterFieldLast Then SToSave SSTabAgencia.Tab
'           End If
'        End If
'End Sub
'
'Private Sub txtEmail_LostFocus()
'        txtEmail.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtEndereco_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtEndereco_GotFocus()
'        txtEndereco.SelLength = txtEndereco.MaxLength
'        txtEndereco.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtNumero.SetFocus
'End Sub
'
'Private Sub txtEndereco_LostFocus()
'        txtEndereco.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtEstado_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtEstado_GotFocus()
'        txtEstado.SelLength = txtEstado.MaxLength
'        txtEstado.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtEstado_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FAgencia("Estado", SSTabAgencia.Tab) Then txtGerente.SetFocus
'        End If
'End Sub
'
'Private Sub txtEstado_LostFocus()
'        txtEstado.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtGerente_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtGerente_GotFocus()
'        txtGerente.SelLength = txtGerente.MaxLength
'        txtGerente.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtGerente_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtDDD.SetFocus
'End Sub
'
'Private Sub txtGerente_LostFocus()
'        txtGerente.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtIDAgencia_Change()
'          SSTabAgencia.TabEnabled(1) = Trim(txtIDAgencia.Text) <> vbNullString
'End Sub
'
'Private Sub txtLimite_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLimite_GotFocus()
'        txtLimite.SelLength = txtLimite.MaxLength
'        txtLimite.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtLimite_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           actDataAbertura.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLimite_LostFocus()
'        txtLimite.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNomeAgencia_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNomeAgencia_GotFocus()
'        txtNomeAgencia.SelLength = txtNomeAgencia.MaxLength
'        txtNomeAgencia.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNomeAgencia_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FAgencia("NomeAgencia", SSTabAgencia.Tab) Then MasCep.SetFocus
'        End If
'End Sub
'
'Private Sub txtNomeAgencia_LostFocus()
'        txtNomeAgencia.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNroConta_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNroConta_GotFocus()
'        txtNroConta.SelLength = txtNroConta.MaxLength
'        txtNroConta.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNroConta_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then txtLimite.SetFocus
'End Sub
'
'Private Sub txtNroConta_LostFocus()
'        txtNroConta.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNumero_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNumero_GotFocus()
'        txtNumero.SelLength = txtNumero.MaxLength
'        txtNumero.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtNumero_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtComplemento.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtNumero_LostFocus()
'        txtNumero.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtNumeroAgencia_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtNumeroAgencia_GotFocus()
'        With txtNumeroAgencia
'               .SelLength = .MaxLength
'               .BackColor = IniColorGoFocus
'               Me.Caption = "Cadastro de Agências e Contas: " & .Text & "-" & txtNomeAgencia.Text
'        End With
'End Sub
'
'Private Sub txtNumeroAgencia_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FAgencia("NroAgencia", SSTabAgencia.Tab) Then
'              S_Message "Ativando auto busca pelo nro da agencia "
'                              With rstAgencia
'                                     If .RecordCount > 0 Then .MoveFirst
'                                     .Find "NroAgencia='" & txtNumeroAgencia.Text & "'"
'                                     If Not .EOF Then SToLoad SSTabAgencia.Tab
'                              End With
'           End If
'           txtNomeAgencia.SetFocus
'        End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtNumeroAgencia_LostFocus()
'        txtNumeroAgencia.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtRamal_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtRamal_GotFocus()
'        txtRamal.SelLength = txtRamal.MaxLength
'        txtRamal.BackColor = IniColorGoFocus
'End Sub
'
'Private Sub txtRamal_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtEmail.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtRamal_LostFocus()
'        txtRamal.BackColor = IniColorLostFocus
'End Sub
