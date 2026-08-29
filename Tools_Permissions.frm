VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form ToolsPermissions 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Permissões: Grupos/Usuários"
   ClientHeight    =   8715
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   15435
   Icon            =   "Tools_Permissions.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8715
   ScaleWidth      =   15435
   Begin MSComDlg.CommonDialog CommonDialogPermission 
      Left            =   14520
      Top             =   8040
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6135
      Left            =   13680
      ScaleHeight     =   6135
      ScaleWidth      =   1815
      TabIndex        =   39
      Top             =   960
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   4
         Left            =   120
         TabIndex        =   40
         ToolTipText     =   "Exclusão da Senha"
         Top             =   120
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Tools_Permissions.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   120
         TabIndex        =   41
         ToolTipText     =   "Gravar ou Alterar uma Senha"
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Tools_Permissions.frx":0E81
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   6
         Left            =   120
         TabIndex        =   42
         ToolTipText     =   "Incluir uma nova Senha"
         Top             =   2040
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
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
         Picture         =   "Tools_Permissions.frx":100C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   7
         Left            =   120
         TabIndex        =   43
         ToolTipText     =   "Sair do Modulo de Senhas"
         Top             =   3000
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1296
         Caption         =   "Sair  "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tools_Permissions.frx":11A6
         BackColor       =   14215660
      End
   End
   Begin TabDlg.SSTab SSTabPermissions 
      Height          =   7695
      Left            =   3840
      TabIndex        =   2
      Top             =   960
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   13573
      _Version        =   393216
      TabOrientation  =   1
      Tab             =   1
      TabHeight       =   706
      ForeColor       =   8421504
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Grupo"
      TabPicture(0)   =   "Tools_Permissions.frx":1398
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FramePermissoes(1)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Usuário"
      TabPicture(1)   =   "Tools_Permissions.frx":13B4
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "SSTabUser"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Permissões"
      TabPicture(2)   =   "Tools_Permissions.frx":13D0
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "LabelPermissoes(0)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "LabelPermissoes(1)"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "FramePermissoes(2)"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).ControlCount=   3
      Begin VB.Frame FramePermissoes 
         Caption         =   "Permissões:"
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
         Height          =   7095
         Index           =   2
         Left            =   -74880
         TabIndex        =   34
         Top             =   45
         Visible         =   0   'False
         Width           =   9615
         Begin VB.TextBox txtIDPerfil 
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
            Left            =   3480
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   0
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSComctlLib.TreeView TreeViewPermissoes 
            Height          =   6615
            Left            =   120
            TabIndex        =   35
            Top             =   360
            Width           =   9465
            _ExtentX        =   16695
            _ExtentY        =   11668
            _Version        =   393217
            LabelEdit       =   1
            LineStyle       =   1
            Style           =   6
            Checkboxes      =   -1  'True
            SingleSel       =   -1  'True
            BorderStyle     =   1
            Appearance      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin TabDlg.SSTab SSTabUser 
         Height          =   7155
         Left            =   0
         TabIndex        =   9
         Top             =   15
         Width           =   9735
         _ExtentX        =   17171
         _ExtentY        =   12621
         _Version        =   393216
         TabHeight       =   617
         ForeColor       =   8421504
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Dados do Usuário"
         TabPicture(0)   =   "Tools_Permissions.frx":13EC
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FramePermissoes(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Estado de Logon"
         TabPicture(1)   =   "Tools_Permissions.frx":1408
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FramePermissoes(3)"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Foto"
         TabPicture(2)   =   "Tools_Permissions.frx":1424
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "FramePermissoes(4)"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         Begin VB.Frame FramePermissoes 
            Caption         =   "Foto"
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
            Height          =   6570
            Index           =   4
            Left            =   -74880
            TabIndex        =   31
            Top             =   480
            Width           =   9495
            Begin VB.CommandButton butPathImagem 
               Caption         =   "Inserir imagem do Usuário..."
               Height          =   315
               Left            =   2880
               Style           =   1  'Graphical
               TabIndex        =   8
               Top             =   3840
               Width           =   3615
            End
            Begin VB.TextBox txtPathFotoUser 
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
               MaxLength       =   255
               TabIndex        =   32
               Top             =   3480
               Visible         =   0   'False
               Width           =   3855
            End
            Begin VB.Image ImageFotoUser 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   2655
               Left            =   2760
               Stretch         =   -1  'True
               Top             =   600
               Width           =   3855
            End
            Begin VB.Image ImagePermission 
               Height          =   480
               Index           =   3
               Left            =   120
               Picture         =   "Tools_Permissions.frx":1440
               Top             =   315
               Width           =   480
            End
         End
         Begin VB.Frame FramePermissoes 
            Caption         =   "Logon"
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
            Height          =   6570
            Index           =   3
            Left            =   -74880
            TabIndex        =   27
            Top             =   480
            Width           =   9495
            Begin VB.CheckBox cheUserMudarNoExpirar 
               Caption         =   "Avisar a expiração da senha ?"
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
               Left            =   3240
               TabIndex        =   33
               Top             =   840
               Width           =   3375
            End
            Begin VB.CheckBox cheUserMudarNoLogon 
               Caption         =   "Mudar a senha no primeiro Logon ?"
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
               Left            =   3240
               TabIndex        =   29
               Top             =   360
               Width           =   3495
            End
            Begin VB.TextBox txtLembreteUser 
               Height          =   285
               Left            =   3240
               MaxLength       =   50
               TabIndex        =   28
               Top             =   1800
               Width           =   3495
            End
            Begin VB.Image ImagePermission 
               Height          =   480
               Index           =   2
               Left            =   120
               Picture         =   "Tools_Permissions.frx":174A
               Top             =   315
               Width           =   480
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Lembrete para senha ao esquece-la:"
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
               Index           =   7
               Left            =   3240
               TabIndex        =   30
               Top             =   1560
               Width           =   3315
            End
         End
         Begin VB.Frame FramePermissoes 
            Caption         =   "Usuário:"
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
            Height          =   6555
            Index           =   0
            Left            =   120
            TabIndex        =   10
            Top             =   480
            Width           =   9495
            Begin VB.TextBox txtNomeUser 
               Height          =   285
               Left            =   3120
               MaxLength       =   50
               TabIndex        =   18
               Top             =   360
               Width           =   2895
            End
            Begin VB.TextBox txtLoginUser 
               Height          =   285
               Left            =   3120
               MaxLength       =   50
               TabIndex        =   17
               ToolTipText     =   "Este campo será apelido no sistema.  Informe algo com o tamanho maior que 4 posições."
               Top             =   720
               Width           =   2895
            End
            Begin VB.TextBox txtSenhaUser 
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   3120
               MaxLength       =   20
               PasswordChar    =   "*"
               TabIndex        =   16
               ToolTipText     =   "Informe uma senha com mais de 5 posições."
               Top             =   1080
               Width           =   2895
            End
            Begin VB.TextBox txtRepeteUser 
               Height          =   285
               IMEMode         =   3  'DISABLE
               Left            =   3120
               MaxLength       =   20
               PasswordChar    =   "*"
               TabIndex        =   15
               Top             =   1440
               Width           =   2895
            End
            Begin VB.TextBox txtQuantidadeUser 
               Alignment       =   1  'Right Justify
               Height          =   285
               Left            =   3120
               MaxLength       =   2
               TabIndex        =   14
               Text            =   "1"
               Top             =   2160
               Width           =   855
            End
            Begin VB.TextBox txtIDUser 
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
               Left            =   5280
               Locked          =   -1  'True
               TabIndex        =   12
               Top             =   1800
               Visible         =   0   'False
               Width           =   1095
            End
            Begin VB.CheckBox cheBloqueioUser 
               Caption         =   "&Bloquear Usuário:"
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
               Height          =   255
               Left            =   3120
               TabIndex        =   11
               Top             =   3000
               Width           =   1935
            End
            Begin SimpleCombo.Combo comGrupo 
               Height          =   315
               Left            =   3120
               TabIndex        =   13
               Top             =   2520
               Visible         =   0   'False
               Width           =   2895
               _ExtentX        =   5106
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
            Begin rdActiveDate.ActiveDate actExpiracaoUser 
               Height          =   315
               Left            =   3120
               TabIndex        =   19
               Top             =   1800
               Width           =   1695
               _ExtentX        =   2990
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
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Nome Completo:"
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
               Index           =   0
               Left            =   1560
               TabIndex        =   26
               Top             =   360
               Width           =   1515
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Nome de Login:"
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
               Left            =   1530
               TabIndex        =   25
               Top             =   720
               Width           =   1425
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Senha:"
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
               Left            =   2325
               TabIndex        =   24
               Top             =   1080
               Width           =   630
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Confirmação da Senha:"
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
               Left            =   855
               TabIndex        =   23
               Top             =   1440
               Width           =   2100
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Data de Expiração:"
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
               Index           =   4
               Left            =   1200
               TabIndex        =   22
               Top             =   1800
               Width           =   1725
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Quantidade de Login:"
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
               Index           =   5
               Left            =   1035
               TabIndex        =   21
               Top             =   2160
               Width           =   1920
            End
            Begin VB.Label LabelUsuario 
               AutoSize        =   -1  'True
               Caption         =   "Grupo:"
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
               Index           =   6
               Left            =   2355
               TabIndex        =   20
               Top             =   2520
               Visible         =   0   'False
               Width           =   600
            End
            Begin VB.Image ImagePermission 
               Height          =   480
               Index           =   1
               Left            =   120
               Picture         =   "Tools_Permissions.frx":1A54
               Top             =   315
               Width           =   480
            End
         End
      End
      Begin VB.Frame FramePermissoes 
         Caption         =   "Grupo:"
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
         Height          =   7095
         Index           =   1
         Left            =   -74880
         TabIndex        =   3
         Top             =   120
         Width           =   9615
         Begin VB.CheckBox cheGrupo 
            Caption         =   "Bloquear o Grupo:"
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
            Left            =   3120
            TabIndex        =   7
            Top             =   1080
            Width           =   1935
         End
         Begin VB.TextBox txtIDGrupo 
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
            TabIndex        =   6
            Top             =   2520
            Visible         =   0   'False
            Width           =   1095
         End
         Begin rdActiveDate.ActiveDate actDataExpiracao 
            Height          =   315
            Left            =   3120
            TabIndex        =   1
            Top             =   720
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.TextBox txtGrupoNome 
            Height          =   285
            Left            =   3120
            MaxLength       =   50
            TabIndex        =   0
            Top             =   360
            Width           =   2775
         End
         Begin VB.Image ImagePermission 
            Height          =   480
            Index           =   0
            Left            =   120
            Picture         =   "Tools_Permissions.frx":1E96
            Top             =   315
            Width           =   480
         End
         Begin VB.Label LabelUsuario 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Data de Expiração:"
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
            Index           =   9
            Left            =   1320
            TabIndex        =   5
            Top             =   720
            Width           =   1725
         End
         Begin VB.Label LabelUsuario 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome do Grupo:"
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
            Index           =   8
            Left            =   1560
            TabIndex        =   4
            Top             =   360
            Width           =   1485
         End
      End
      Begin VB.Label LabelPermissoes 
         BackStyle       =   0  'Transparent
         Caption         =   "Após selecionar as permissões efetue a gravação."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Index           =   1
         Left            =   -74040
         TabIndex        =   37
         Top             =   2520
         Width           =   4815
      End
      Begin VB.Label LabelPermissoes 
         BackStyle       =   0  'Transparent
         Caption         =   "Seleciona do lado (esquerdo) um Usuário ou Grupo."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Index           =   0
         Left            =   -74040
         TabIndex        =   36
         Top             =   720
         Width           =   4815
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Height          =   915
      Left            =   0
      TabIndex        =   38
      Top             =   0
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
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
      Picture         =   "Tools_Permissions.frx":22D8
   End
   Begin VB.PictureBox PicturePermission 
      BackColor       =   &H00C0FFFF&
      Height          =   7455
      Left            =   0
      ScaleHeight     =   7395
      ScaleWidth      =   3795
      TabIndex        =   44
      Top             =   4560
      Visible         =   0   'False
      Width           =   3855
      Begin VB.Label LabelPermission 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dicas e Observações:"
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
         Height          =   360
         Index           =   0
         Left            =   360
         TabIndex        =   51
         Top             =   0
         Width           =   3075
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "Sua senha sempre deve começar com letras. Mescle entre Letras e Números."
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
         Height          =   480
         Index           =   1
         Left            =   120
         TabIndex        =   50
         Top             =   360
         Width           =   3585
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "Evite colocar data de nascimento, RG, CPF ou qualquer outro número ligado diretamente a você."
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
         Height          =   840
         Index           =   2
         Left            =   120
         TabIndex        =   49
         Top             =   960
         Width           =   3585
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "Evite sequências númericas como: ""123456"", ""9999""."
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
         Height          =   480
         Index           =   3
         Left            =   120
         TabIndex        =   48
         Top             =   1800
         Width           =   3585
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "Evite nomes de parentes, animais de estimação, placa de carros e etc."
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
         Height          =   480
         Index           =   4
         Left            =   120
         TabIndex        =   47
         Top             =   2520
         Width           =   3585
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "NUNCA, jamais passe sua senha para ninguém, sua segurança depende disto."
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
         Height          =   480
         Index           =   5
         Left            =   120
         TabIndex        =   46
         Top             =   3200
         Width           =   3585
      End
      Begin VB.Label LabelPermission 
         BackStyle       =   0  'Transparent
         Caption         =   "Lembre-se, ao logar (acessar) o sistema com sua senha, tudo o que fizer estará sendo acompanhado pelo sistema."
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
         Height          =   720
         Index           =   6
         Left            =   120
         TabIndex        =   45
         Top             =   3840
         Width           =   3705
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPermissions 
      Height          =   6855
      Left            =   0
      TabIndex        =   52
      Top             =   960
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   12091
      _Version        =   393216
      FixedCols       =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   13800
      TabIndex        =   54
      Top             =   7440
      Width           =   1575
      _ExtentX        =   2778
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
      Picture         =   "Tools_Permissions.frx":22F4
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "ToolsPermissions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstGrupo As New ADODB.Recordset
Dim rstUsuario As New ADODB.Recordset
Dim rstAcessos As New ADODB.Recordset
Dim SqlViewGrupo As String
Dim SqlViewUsuario As String
Dim SqlViewAcessos As String
Dim SqlViewModulos As String
Dim FlagAba As Boolean
Dim Nos As Node
Dim nodx As Node
Dim xModulos As String
Dim xOpcoes As String
Dim zOpcoes As String
Dim xEventos As String
Dim zEventos As String

Private Sub SInfoRegister(argAba As Integer)
        Select Case argAba
               Case 0: McroundbuttonRodape.Caption = CStr(rstGrupo.AbsolutePosition) & "/" & CStr(rstGrupo.RecordCount)
               Case 1: McroundbuttonRodape.Caption = CStr(rstUsuario.AbsolutePosition) & "/" & CStr(rstUsuario.RecordCount)
               Case 2
        End Select
End Sub



Private Sub STitles(argAba As Integer)
        S_Message "Cria o cabecalho..."
                  With MSHFlexGridPermissions
                       .Clear
                       .Rows = 2
                       .Cols = 3
                       Select Case argAba
                              Case 0
                                   .Row = 0
                                   .Col = 0: .Text = "ID": .ColWidth(0) = 0
                                   .Col = 1: .Text = "Grupo": .ColWidth(1) = 3700
                                   .Col = 2: .Text = "Expiração": .ColWidth(2) = 0 '1200
                              Case 1
                                   .Row = 0
                                   .Col = 0: .Text = "ID": .ColWidth(0) = 0
                                   .Col = 1: .Text = "Usuário": .ColWidth(1) = 3700
                                   .Col = 2: .Text = "Expiração": .ColWidth(2) = 0 '1200
                              Case 2
                                   .Row = 0
                                   .Col = 0: .Text = "ID": .ColWidth(0) = 0
                                   .Col = 1: .Text = "Nome": .ColWidth(1) = 2500
                                   .Col = 2: .Text = "Tipo": .ColWidth(2) = 1200
                        End Select
                  End With
                  
        S_EndOFMessage
End Sub
Rem ***

Rem ***
Private Sub SListViewPermission(argAba As Integer)
        Dim CountForBar As Integer
        Dim CountFor As Integer
        Dim rstGrid As New ADODB.Recordset
        Dim cmdGrid As New ADODB.Command
        
        STitles argAba
        Set cmdGrid.ActiveConnection = CnnConexao
        Select Case argAba
               Case 0 'Grupo
                    cmdGrid.CommandText = "SP_AcessosGrupos"
               Case 1 'Usuario
                    cmdGrid.CommandText = "SP_AcessoUsuarios"
               Case 2 'Perfil
                    cmdGrid.CommandText = "SP_AcessoPerfil"
        End Select
        Set rstGrid = cmdGrid.Execute(, , adCmdStoredProc)
        With rstGrid
             If rstGrid.RecordCount = 0 Then
                .Close
                
                Set rstGrid = Nothing
                Set cmdGrid = Nothing
                Exit Sub
             End If
             
             S_Message "Carga de registro..."
                        If .RecordCount > 0 Then rstGrid.MoveFirst
                        Do While Not .EOF
                                 MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Rows - 1, 0) = .Fields(0)
                                 MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Rows - 1, 1) = .Fields(1)
                                 MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Rows - 1, 2) = IIf(IsNull(.Fields(2)), 0, .Fields(2))
                                 MSHFlexGridPermissions.AddItem vbNullString
                                 
                                 .MoveNext
                        Loop
                        
                        .Close
                
                        Set rstGrid = Nothing
                        Set cmdGrid = Nothing
        End With

        S_EndOFMessage
End Sub
Rem ***

Private Sub SPosicionamento(argWho As Integer)
        Select Case argWho
               Case 0
                    If Not rstGrupo.BOF Or Not rstGrupo.EOF Then
                       Select Case IniRegisterPositioning
                              Case Is = 0
                                   If rstGrupo.RecordCount > 0 Then rstGrupo.MoveFirst
                                   SToLoad argWho
                              Case Is = 1
                                   If rstGrupo.RecordCount > 0 Then rstGrupo.MoveLast
                                   SToLoad argWho
                              Case Is = 2
                                   SToNew argWho
                       End Select
                    End If
               Case 1
                    If Not rstUsuario.BOF Or Not rstUsuario.EOF Then
                       Select Case IniRegisterPositioning
                              Case Is = 0
                                   If rstUsuario.RecordCount > 0 Then rstUsuario.MoveFirst
                                   SToLoad argWho
                              Case Is = 1
                                   If rstUsuario.RecordCount > 0 Then rstUsuario.MoveLast
                                   SToLoad argWho
                              Case Is = 2
                                   SToNew argWho
                       End Select
                    End If
           End Select
End Sub

Private Sub SNos()
        S_Message "Estabelecendo conexão com  as tabelas"
                  Let SqlViewModulos = "Select * From Acessos_Modulos Where Acessos_Modulos.FlagExclusao=False order by Acessos_Modulos.ID_Modulo"

        S_Message "Carregando a árvore..."
                With TreeViewPermissoes
                       .Nodes.Clear
                       Set Nos = .Nodes.Add(, , "Root", "[Módulos]")
                       .Sorted = True

                       'Modulos
                       S_Message "Abrindo tabela de Modulos..."
                                 Dim rstModulos As New ADODB.Recordset
                                 Set rstModulos = CreateObject("ADODB.RecordSet")
                                 Set rstModulos.ActiveConnection = CnnConexao
                                 rstModulos.Open SqlViewModulos, CnnConexao, adOpenKeyset, adCmdTable

                       If rstModulos.RecordCount > 0 Then
                           rstModulos.MoveFirst
                           Do While Not rstModulos.EOF
                                       Let xModulos = "Root_" & CStr(rstModulos!ID_Modulo)
                                       .Nodes.Add "Root", tvwChild, xModulos, rstModulos!Modulo
                                       
                                       'Opcoes
                                       S_Message "Abrindo tabela de Opções..."
                                                 Dim cmdOpcoes As New ADODB.Command
                                                 Dim rstOpcoes As New ADODB.Recordset
                                                 
                                                 Set cmdOpcoes.ActiveConnection = CnnConexao
                                                     cmdOpcoes.CommandText = "SP_AcessosOpcoes"
                                                 Set rstOpcoes = cmdOpcoes.Execute(, rstModulos!ID_Modulo, adCmdStoredProc)
                                                 If rstOpcoes.RecordCount > 0 Then
                                                    rstOpcoes.MoveFirst
                                                    Do While Not rstOpcoes.EOF
                                                             xOpcoes = "Root_" & CStr(rstOpcoes!ID_Modulo)
                                                             zOpcoes = "Opcoes_" & CStr(rstOpcoes!ID_Opcoes)
                                                             .Nodes.Add xOpcoes, tvwChild, zOpcoes, rstOpcoes!Descricao
                                                             
                                                             'Eventos
                                                             Dim cmdEventos As New ADODB.Command
                                                             Dim rstEventos As New ADODB.Recordset
                                                             
                                                             Set cmdEventos.ActiveConnection = CnnConexao
                                                                 cmdEventos.CommandText = "SP_AcessosEventos"
                                                             Set rstEventos = cmdEventos.Execute(, rstOpcoes!ID_Opcoes, adCmdStoredProc)
                                                              
                                                             If rstEventos.RecordCount > 0 Then
                                                               rstEventos.MoveFirst
                                                               Do While Not rstEventos.EOF
                                                                           xEventos = "Opcoes_" & CStr(rstEventos!ID_Opcoes)
                                                                           zEventos = rstEventos!Code
                                                                           .Nodes.Add xEventos, tvwChild, zEventos, rstEventos!NameEvento
                                                                           rstEventos.MoveNext
                                                               Loop
                                                            End If
                                                            rstEventos.Close
                                                            
                                                            Set rstEventos = Nothing
                                                            Set cmdEventos = Nothing
                                                             
                                                            rstOpcoes.MoveNext
                                                    Loop
                                                 End If
                                                 rstOpcoes.Close
                                                 
                                                 Set rstOpcoes = Nothing
                                                 Set cmdOpcoes = Nothing
                                        
                                       rstModulos.MoveNext
                                       .Sorted = True
                           Loop
                       End If
                End With
        Nos.Expanded = True

        S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SLastRegister(argAba As Integer)
        Select Case argAba
               Case 0: F_NavigateRegister rstGrupo, MOVE_LAST, Me
               Case 1: F_NavigateRegister rstUsuario, MOVE_LAST, Me
        End Select
        SToLoad argAba
End Sub

Private Sub SNextRegister(argAba As Integer)
        Select Case argAba
               Case 0: F_NavigateRegister rstGrupo, MOVE_NEXT, Me
               Case 1: F_NavigateRegister rstUsuario, MOVE_NEXT, Me
        End Select
        SToLoad argAba
End Sub

Private Sub SPreviousRegister(argAba As Integer)
        Select Case argAba
               Case 0: F_NavigateRegister rstGrupo, MOVE_PREVIOUS, Me
               Case 1: F_NavigateRegister rstUsuario, MOVE_PREVIOUS, Me
        End Select
        SToLoad argAba
End Sub

Private Sub SFirstRegister(argAba As Integer)
        Select Case argAba
               Case 0: F_NavigateRegister rstGrupo, MOVE_FIRST, Me
               Case 1: F_NavigateRegister rstUsuario, MOVE_FIRST, Me
        End Select
        SToLoad argAba
End Sub

Private Sub SToLoad(argAba As Integer)
On Error GoTo errGoSToLoad

        SToNew argAba

        Select Case argAba
               Case 0 ' grupo
                    With rstGrupo
                         If .BOF Then Exit Sub
                         If .EOF Then Exit Sub

                         S_Message "Carregando do informação do banco de dados..."
                                   txtIDGrupo.Text = !ID_Grupo
                                   If Not IsNull(!NomeGrupo) Then txtGrupoNome.Text = !NomeGrupo
                                   If Not IsNull(!DataExpiracao) Then actDataExpiracao.Text = !DataExpiracao
                                   cheGrupo.Value = IIf(!FlagBloqueado, 1, 0)
                    End With
               Case 1 'usuario
                    With rstUsuario
                         If .BOF Then Exit Sub
                         If .EOF Then Exit Sub

                         S_Message "Carregando do informação do banco de dados..."
                                   txtIDUser.Text = !ID_Usuario
                                   If Not IsNull(!NomeCompleto) Then txtNomeUser.Text = !NomeCompleto
                                   If Not IsNull(!NomeLogin) Then txtLoginUser.Text = !NomeLogin
                                   If Not IsNull(!Senha) Then txtSenhaUser.Text = !Senha
                                   If Not IsNull(!DataExpiracao) Then actExpiracaoUser.Text = !DataExpiracao
                                   If Not IsNull(!QuantidadeLogin) Then txtQuantidadeUser.Text = !QuantidadeLogin
                                   If Not IsNull(!ID_Grupo) Then comGrupo.id = !ID_Grupo
                                   cheBloqueioUser.Value = IIf(!FlagBloqueado, 1, 0)
                                   cheUserMudarNoLogon.Value = IIf(!FlagPrimeiroLogon, 1, 0)
                                   cheUserMudarNoExpirar.Value = IIf(!FlagSenhaAoExpirar, 1, 0)
                                   If Not IsNull(!LembreteSenha) Then txtLembreteUser.Text = !LembreteSenha
                                   If Not IsNull(!PathFoto) Then txtPathFotoUser.Text = !PathFoto

                                   SSTabUser.Tab = 0
                                   PicturePermission.Visible = False
                    End With
               Case 2 'Perfil
                    With TreeViewPermissoes
                        If .Tag <> vbNullString Then
                           Dim rstPerfil As New ADODB.Recordset
                           Dim cmdPerfil As New ADODB.Command
                           Dim ForCountPerfil As Integer
                           
                           Set cmdPerfil.ActiveConnection = CnnConexao
                               cmdPerfil.CommandText = "SP_AcessosAcessos"
                           Set rstPerfil = cmdPerfil.Execute(, TreeViewPermissoes.Tag, adCmdStoredProc)
                           SNos
                           If rstPerfil.RecordCount > 0 Then
                              Do While Not rstPerfil.EOF
                                       For ForCountPerfil = 1 To .Nodes.Count
                                           Debug.Print .Nodes(ForCountPerfil).Key & " / " & rstPerfil!Acessos
                                           If Not .Nodes(ForCountPerfil).Checked Then
                                              .Nodes(ForCountPerfil).Checked = (.Nodes(ForCountPerfil).Key = rstPerfil!Acessos)
                                           End If
                                       Next
                                       rstPerfil.MoveNext
                              Loop
                           End If
                        End If
                    End With
        End Select

        SInfoRegister SSTabPermissions.Tab
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SToExclude(argAba As Integer)
On Error GoTo errGoSToExclude

        Dim Flag As Boolean

        Select Case argAba
               Case 0
                    If Trim(txtIDGrupo.Text) = vbNullString Then
                       S_ErroBox "Sem Grupo ativo...", _
                                     "Para poder excluir é necessário que o Grupo esteja ativo em tela.", _
                                     "Exclusão cancelada..."
                       GoTo GoSToExclude
                    End If
                                
                    If MsgBox("Deseja realmente Excluir este Grupo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
                                
                    S_Message "Excluindo registro..."
                            If F_ExcludeRegister("Acessos_Grupos", txtIDGrupo.Text, "Grupo") Then
                               MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                               SToNew SSTabPermissions.Tab
                            Else
                               MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                            End If
                            rstGrupo.Requery
               Case 1
                    If Trim(txtIDUser.Text) = vbNullString Then
                       S_ErroBox "Sem Usuário ativo...", _
                                     "Para poder excluir é necessário que o Usuário esteja ativo em tela.", _
                                     "Exclusão cancelada..."
                       GoTo GoSToExclude
                    End If
                                
                    If MsgBox("Deseja realmente Excluir este Usuário ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
                                
                    S_Message "Excluindo registro..."
                            If F_ExcludeRegister("Acessos_Usuarios", txtIDUser.Text, "Usuario") Then
                               MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                               SToNew SSTabPermissions.Tab
                            Else
                               MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                            End If
                            rstUsuario.Requery
        End Select
        
        SListViewPermission argAba

GoSToExclude:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argAba As Integer)
On Error GoTo errGoSToSave
        
        Select Case argAba
               Case 0
                    S_Message "Consistindo dos dados para gravação..."
                              If Not FPermission("NomeGrupo", 0) Then Exit Sub
                              
                    S_Message "Gravando..."
                              With rstGrupo
                                   If Trim(txtIDGrupo.Text) = vbNullString Then
                                      .AddNew
                                   Else
                                      If .RecordCount > 0 Then .MoveFirst
                                      .Find "ID_Grupo=" & txtIDGrupo.Text
                                      If Not .EOF Then
                                         If MsgBox("Grupo já existe, Deseja altera-lo ?", _
                                                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                   "Pedido de Alteração...") = vbNo Then GoTo errGoSToSave
                                      End If
                                   End If

                                   'aba 0
                                   !NomeGrupo = IIf(Trim(txtGrupoNome.Text) = vbNullString, Null, txtGrupoNome.Text)
                                   !DataExpiracao = IIf(Trim(actDataExpiracao.Text) = vbNullString, Null, actDataExpiracao.Text)
                                   !FlagBloqueado = IIf(cheGrupo.Value = 1, True, False)
                                   If IsNull(rstGrupo!DataCadastro) Then !DataCadastro = Date
                                   .Update
                                   txtIDGrupo.Text = rstGrupo!ID_Grupo
                              End With
               Case 1
                    If Not FPermission("QuantidadeUser", 1) Then Exit Sub
                    If Not FPermission("SenhaUser", 1) Then Exit Sub
                    If Not FPermission("LoginUser", 1) Then Exit Sub
                    If Not FPermission("NomeUser", 1) Then Exit Sub

                    S_Message "Gravando..."
                              With rstUsuario
                                   If Trim(txtIDUser.Text) = vbNullString Then
                                      .AddNew
                                   Else
                                      If .RecordCount > 0 Then .MoveFirst
                                         .Find "ID_Usuario=" & txtIDUser.Text
                                         If Not .EOF Then
                                            If MsgBox("Usuário já existe, Deseja altera-lo ?", _
                                                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                                      "Pedido de Alteração...") = vbNo Then GoTo errGoSToSave
                                            End If
                                         End If
                                             
                                         'aba 0
                                         !NomeCompleto = IIf(Trim(txtNomeUser.Text) = vbNullString, Null, txtNomeUser.Text)
                                         !NomeLogin = IIf(Trim(txtLoginUser.Text) = vbNullString, Null, txtLoginUser.Text)
                                         !Senha = F_EncryptText(IIf(Trim(txtSenhaUser.Text) = vbNullString, vbNullString, txtSenhaUser.Text), "Password")
                                         !DataExpiracao = IIf(Trim(actExpiracaoUser.Text) = vbNullString, Null, actExpiracaoUser.Text)
                                         !QuantidadeLogin = IIf(Trim(txtQuantidadeUser.Text) = vbNullString, 1, txtQuantidadeUser.Text)
                                         !ID_Grupo = comGrupo.id
                                         !FlagBloqueado = IIf(cheBloqueioUser.Value = 1, True, False)
                                         !FlagPrimeiroLogon = IIf(cheUserMudarNoLogon.Value = 1, True, False)
                                         !FlagSenhaAoExpirar = IIf(cheUserMudarNoExpirar.Value = 1, True, False)
                                         !LembreteSenha = IIf(Trim(txtLembreteUser.Text) = vbNullString, 1, txtLembreteUser.Text)
                                         !PathFoto = IIf(Trim(txtPathFotoUser.Text) = vbNullString, 1, txtPathFotoUser.Text)
                                         !FlagTipo = False
                                         If IsNull(!DataCadastro) Then !DataCadastro = Date
                                         .Update
                        
                                         SToNew argAba
                                   End With
               Case 2 'Perfil
                    If TreeViewPermissoes.Tag = vbNullString Then
                       S_ErroBox "Grupo ou Usuário não selecionado", _
                                 "Selecione um Grupo ou Usuário", _
                                 "Validação de gravação."
                       Exit Sub
                    End If
                    
                    S_Message "Gravando..."
                              With TreeViewPermissoes
                                   CnnConexao.Execute ("Delete From Acessos_Acessos Where ID_Usuario=" & .Tag)
                                         
                                   On Error GoTo errSToSaveTrans
                                   CnnConexao.BeginTrans
                                   
                                   Dim ForCountGrid As Integer
                                   For ForCountGrid = 1 To .Nodes.Count
                                       Debug.Print .Nodes(ForCountGrid).Key
                                       If .Nodes(ForCountGrid).Checked Then
                                          CnnConexao.Execute ("Insert Into Acessos_Acessos (ID_Usuario, Acessos, DataCadastro) " & _
                                                             "Values (" & .Tag & ", '" & .Nodes(ForCountGrid).Key & "', '" & Date & "')")
                                       End If
                                   Next
                                   
                                   CnnConexao.CommitTrans
                                   MsgBox "Gravação concluída com sucesso.", vbOKOnly, "Gravação Efetuada!"
                                   On Error GoTo 0
                              End With
        End Select
        SListViewPermission argAba
        SInfoRegister argAba
        S_EndOFMessage

        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Exit Sub
        
errSToSaveTrans:
        CnnConexao.RollbackTrans
        S_EndOFMessage
        MsgBox "Erro no comando DDL do banco de dados", vbOKOnly, "Falha na gravação"
End Sub

Private Sub SToNew(aAba As Integer)
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If

        Select Case aAba
               Case 0
                    txtIDGrupo.Text = vbNullString
                    txtGrupoNome.Text = vbNullString
                    actDataExpiracao.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)

                    txtGrupoNome.SetFocus
               Case 1
                    txtIDUser.Text = vbNullString
                    txtNomeUser.Text = vbNullString
                    txtLoginUser.Text = vbNullString
                    txtSenhaUser.Text = vbNullString
                    txtRepeteUser.Text = vbNullString
                    actExpiracaoUser.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
                    txtQuantidadeUser.Text = "0"
                    comGrupo.id = 0
                    cheBloqueioUser.Value = 0

                    cheUserMudarNoLogon.Value = 0
                    cheUserMudarNoExpirar.Value = 0
                    txtLembreteUser.Text = vbNullString

                    txtPathFotoUser.Text = vbNullString
                    PicturePermission.Visible = False
                    txtNomeUser.SetFocus
        End Select
        
        S_EndOFMessage
        Exit Sub
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Function FPermission(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean

        Let Flag = True

        SSTabPermissions.Tab = aAba
        Select Case aField
               Case "QuantidadeUser"
                    If Trim(txtQuantidadeUser.Text) = vbNullString Then txtQuantidadeUser.Text = 1
               Case "RepeteUser"
                    If Trim(txtRepeteUser.Text) <> Trim(txtSenhaUser.Text) Then
                       S_ErroBox "Conferência...", _
                                "A Senha informada não confere com a sua repetição.  Informe novamente a senha e a repetição.", _
                                "Conferência de senha"
                       Flag = False
                    End If
               Case "SenhaUser"
                    If Trim(txtSenhaUser.Text) = vbNullString Then
                       S_ErroBox "Campo vazio...", _
                                "A Senha não pode ficar vazia...", _
                                "Validações de Campos"
                       Flag = False
                    ElseIf Len(txtSenhaUser.Text) < 5 Then
                           S_ErroBox "Tamanho invalido...", _
                                    "O campo Senha está com o tamanho invalido.  Informe algo maior/igual a cinco posicões.", _
                                    "Validações de Campos"
                           Flag = False
                    ElseIf IsNumeric(txtSenhaUser.Text) Then
'                           S_ErroBox "Senha de Risco...", _
'                                    "A senha informada é uma senha de risco pois é composta somente de números.", _
'                                    "Recomendação"
                    End If
               Case "LoginUser"
                    If Trim(txtLoginUser.Text) = vbNullString Then
                       S_ErroBox "Campo vazio...", _
                                "O campo Login não pode ficar vazio...", _
                                "Validações de Campos"
                       Flag = False
                    ElseIf Len(txtLoginUser.Text) < 3 Then
                           S_ErroBox "Tamanho invalido...", _
                                    "O campo Login está com o tamanho invalido.  Informe algo maior/igual a quatro posicões.", _
                                    "Validações de Campos"
                           Flag = False
                    End If
               Case "NomeUser"
                    If Trim(txtNomeUser.Text) = vbNullString Then
                       S_ErroBox "Campo vazio...", _
                                "O campo Nome Completo não pode ficar vazio...", _
                                "Validações de Campos"
                       Flag = False
                    End If
               Case "NomeGrupo"
                    If Trim(txtGrupoNome.Text) = vbNullString Then
                       S_ErroBox "Campo vazio...", _
                                "O campo grupo nome não pode ficar vazio...", _
                                "Validações de Campos"
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                  Case "RepeteUser", "SenhaUser": txtSenhaUser.SetFocus
                  Case "LoginUser": txtLoginUser.SetFocus
                  Case "NomeUser": txtNomeUser.SetFocus
                  Case "NomeGrupo": txtGrupoNome.SetFocus
           End Select
        End If

        FPermission = Flag
End Function

Private Sub actDataExpiracao_GotFocus()
        actDataExpiracao.BackColor = IniColorGoFocus
End Sub

Private Sub actDataExpiracao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SToSave SSTabPermissions.Tab
        End If
End Sub

Private Sub actDataExpiracao_LostFocus()
        actDataExpiracao.BackColor = IniColorLostFocus
End Sub

Private Sub actExpiracaoUser_GotFocus()
        txtGrupoNome.SelLength = txtGrupoNome.MaxLength
        txtGrupoNome.BackColor = IniColorGoFocus
End Sub

Private Sub actExpiracaoUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("ExpiracaoUser", SSTabPermissions.Tab) Then txtQuantidadeUser.SetFocus
        End If
End Sub

Private Sub actExpiracaoUser_LostFocus()
        txtGrupoNome.BackColor = IniColorLostFocus
End Sub

Private Sub butPathImagem_Click()
On Error GoTo errButPathImagem

        S_Message "Procurando caminho das Imagem..."
'                  With CommonDialogPermission
'                       .DialogTitle = "Indique onde esta Instalado a Imagem Deseja..."
'                       .InitDir = IniPathImage
'                       .Filter = "Arqs. BMP(*.bmp)|*.bmp|Todos " & "Args. (*.*)|*.*"
'                       .FilterIndex = 1
'                       .Flags = cldofnfilemustexist + _
'                                cdlOFNHideReadOnly + _
'                                cdlOFNLongNames + _
'                                cllofnexplorer
'                       .CancelError = False
'                       .Action = 2
'
'                       If Not .CancelError Then
'                          txtPathFotoUser.Text = .FileName
'                       End If
'
'                       SToSave SSTabPermissions.tab
'                  End With
                  
        S_EndOFMessage
        Exit Sub

errButPathImagem:
        S_EndOFMessage
End Sub

Private Sub cheBloqueioUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabUser.Tab = 1
           cheUserMudarNoLogon.SetFocus
        End If
End Sub

Private Sub cheUserMudarNoExpirar_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtLembreteUser.SetFocus
End Sub

Private Sub cheUserMudarNoLogon_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cheUserMudarNoExpirar.SetFocus
End Sub

Private Sub comGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabUser.Tab = 1
           cheUserMudarNoLogon.SetFocus
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF6: SToExclude SSTabPermissions.Tab
               Case vbKeyF7: SToSave SSTabPermissions.Tab
               Case vbKeyF8: SToNew SSTabPermissions.Tab
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                    If FlagAba Then
                       SSTabPermissions.Tab = Choose(SSTabPermissions.Tab + 1, 1, 2, 0)
                    Else
                       SSTabUser.Tab = Choose(SSTabUser.Tab + 1, 1, 2, 3, 0)
                    End If
        End Select
End Sub

Private Sub Form_Load()
On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Permissões..."
                  Let VersaoWin = "V1.0.0.1 - Permissões a Grupo/Usuários"
                  S_CentralizaWin HBSLoc, Me, 800
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  
        S_Message "Setar cores da janela"
                  S_Windows Me, "Permissões a Grupo e Usuários", "Permissões", False, False
                  S_BackColor Me
                  Show
                   
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewGrupo = "Select * From Acessos_Grupos " & _
                                     "Where Acessos_Grupos.FlagExclusao=False Order By Acessos_Grupos.NomeGrupo"
                  Let SqlViewUsuario = "Select * From Acessos_Usuarios " & _
                                     "Where Acessos_Usuarios.FlagExclusao=False Order By Acessos_Usuarios.NomeLogin"
                  Let SqlViewAcessos = "Select * From Acessos_Acessos " & _
                                       "Where Acessos_Acessos.FlagExclusao=False"

        S_Message "Abrindo tabela de grupos..."
                  Set rstGrupo = CreateObject("ADODB.RecordSet")
                  Set rstGrupo.ActiveConnection = CnnConexao
                  rstGrupo.Open SqlViewGrupo, , adOpenKeyset, adCmdTable
                  
        S_Message "Abrindo tabela de Usuarios..."
                  Set rstUsuario = CreateObject("ADODB.RecordSet")
                  Set rstUsuario.ActiveConnection = CnnConexao
                  rstUsuario.Open SqlViewUsuario, CnnConexao, adOpenKeyset, adCmdTable
                  
        S_Message "Abrindo tabela de grupos..."
                  Set rstAcessos = CreateObject("ADODB.RecordSet")
                  Set rstAcessos.ActiveConnection = CnnConexao
                  rstAcessos.Open SqlViewAcessos, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  SSTabPermissions.Tab = 0
                  SSTabUser.Tab = 0
                  SListViewPermission SSTabPermissions.Tab

                  Let FlagAba = True
                  SSTabUser.TabEnabled(1) = False
                  SSTabUser.TabEnabled(2) = False

        S_Message "Informação de registro..."
                  SInfoRegister SSTabPermissions.Tab
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento SSTabPermissions.Tab

        S_EndOFMessage
        Exit Sub

GoForm_Load:
        S_ErroBox "Tabela não existe...", "Não foi encontrada alguma tabela que compoem as permissões...", "Verificação de Tabelas..."
        SSTabPermissions.Enabled = False
        Exit Sub
                
errGoForm_Load:
        S_EndOFMessage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstGrupo.Close
        rstUsuario.Close
        rstAcessos.Close

        Set rstGrupo = Nothing
        Set rstUsuario = Nothing
        Set rstAcessos = Nothing

End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
              
        With SSTabPermissions
            Select Case Index
                   Case 7: SToExit
                   Case 6: SToNew SSTabPermissions.Tab
                   Case 5: SToSave SSTabPermissions.Tab
                   Case 4: SToExclude SSTabPermissions.Tab
            End Select
        End With

End Sub

Private Sub MSHFlexGridPermissions_DblClick()
On Error GoTo errMSHFlexGridPermissions

        Select Case SSTabPermissions.Tab
               Case 0
                    S_Message "Buscando Grupo selecionado."
                              With rstGrupo
                                   If .RecordCount > 0 Then .MoveFirst
                                   .Find "ID_Grupo=" & MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 0)
                                   If Not .EOF Then SToLoad SSTabPermissions.Tab
                              End With
               Case 1
                    S_Message "Buscando Usuário selecionado."
                              With rstUsuario
                                   If .RecordCount > 0 Then .MoveFirst
                                   .Find "ID_Usuario=" & MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 0)
                                   If Not .EOF Then SToLoad SSTabPermissions.Tab
                              End With
               Case 2
                    With FramePermissoes(2)
                         .Visible = True
                         .Caption = "Permissões para " & MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 2) & ": " & MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 1)
                         TreeViewPermissoes.Tag = MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 0)
                         SToLoad 2
                         TreeViewPermissoes.SetFocus
                    End With
       End Select
       
       S_EndOFMessage
       Exit Sub
       
errMSHFlexGridPermissions:
        S_EndOFMessage
End Sub

Private Sub SSTabPermissions_Click(PreviousTab As Integer)
On Error GoTo errSSTabPermissions

        S_Message "Abrindo tabela de Grid..."
                  SListViewPermission SSTabPermissions.Tab

        Select Case SSTabPermissions.Tab
               Case 0 'Grupos
               Case 1 'Usuario
                    S_Message "Carregando Grupo"
                              Dim rstCombo As New ADODB.Recordset
                              Dim cmdCombo As New ADODB.Command
                              
                              Set cmdCombo.ActiveConnection = CnnConexao
                                  cmdCombo.CommandText = "SP_AcessosGrupos"
                              Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                              With rstCombo
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      comGrupo.DataArray = .GetRows(.RecordCount)
                                   Else
                                      .Close
                                      Set cmdCombo = Nothing
                                      Set rstCombo = Nothing
                                   End If
                              End With
               Case 2 'Perfil
                    TreeViewPermissoes.Tag = MSHFlexGridPermissions.TextMatrix(MSHFlexGridPermissions.Row, 0)
                    SNos
        End Select
        S_EndOFMessage
        Exit Sub
        
errSSTabPermissions:
        S_EndOFMessage
End Sub

Private Sub TreeViewPermissoes_NodeCheck(ByVal Node As MSComctlLib.Node)
'          Dim NameNo As String
'          Dim SomaSoma As String
'          If Left(Node, 1) = "[" Then Exit Sub
'
'          With TreeViewPermissoes
'               Let NameNo = .Nodes(Node.Index).Key
'
'               If Trim(NameNo) = vbNullString Then Exit Sub
'               Dim i As Long
'               Set nodx = .Nodes(NameNo).Child
'               For i = 1 To .Nodes(NameNo).Children
'                   nodx.Checked = IIf(nodx.Checked, False, True)
'                   Set nodx = nodx.Next
'               Next
'
'               'Gravar
'                If Left$(.Nodes(Node.Index).Key, 1) = "E" Then
'                   If .Nodes(Node.Index).Checked Then
'                      If Trim(ModulolDefinido) = vbNullString Or Trim(OpcaoDefinido) = vbNullString Or Trim(EventoDefinido) = vbNullString Then
'                         S_ErroBox "Algum escolha não foi definida", "Refaça novamente sua escolha..", "Definição de Perfil..."
'                         Exit Sub
'                      End If
'
'                      Let SomaSoma = F_Zero(TreeViewPermissoes.Tag, 4) & ModulolDefinido & OpcaoDefinido & EventoDefinido
'                      With rstAcessos
'                             If .RecordCount > 0 Then .MoveFirst
'                                .Find "Acessos='" & SomaSoma & "'"
'                                If Not .EOF Then
'                                   !FlagExclusao = True
'                                   !LoginExclusao = "Implantação"
'                                   !DataExclusao = Date
'                                   !HoraExclusao = Time
'                                Else
'                                   .AddNew
'                                   !Acessos = SomaSoma
'                                   !DataCadastro = Date
'                               End If
'                               .Update
'
'                               'SLoadUsuario
'                       End With
'                    End If
'                End If
'          End With
          
End Sub

Private Sub TreeViewPermissoes_NodeClick(ByVal Node As MSComctlLib.Node)
'          With TreeViewPermissoes
'                Select Case Left$(.Nodes(Node.Index).Key, 1)
'                         Case "R": Let ModulolDefinido = F_Zero(Right$(.Nodes(Node.Index).Key, Len(.Nodes(Node.Index).Key) - InStrRev(.Nodes(Node.Index).Key, "_")), 4)
'                         Case "O": Let OpcaoDefinido = F_Zero(Right(.Nodes(Node.Index).Key, Len(.Nodes(Node.Index).Key) - InStrRev(.Nodes(Node.Index).Key, "_")), 4)
'                         Case "E": Let EventoDefinido = F_Zero(Right(.Nodes(Node.Index).Key, Len(.Nodes(Node.Index).Key) - InStrRev(.Nodes(Node.Index).Key, "_")), 4)
'                End Select
'
'          End With
'          S_Message ModulolDefinido & "\" & OpcaoDefinido & "\" & EventoDefinido
          
          S_EndOFMessage
End Sub

Private Sub txtGrupoNome_Change()
        ToolsPermissions.Caption = "Permissões Grupo: " & txtGrupoNome.Text
End Sub

Private Sub txtGrupoNome_GotFocus()
        With txtGrupoNome
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtGrupoNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("Nome", SSTabPermissions.Tab) Then actDataExpiracao.SetFocus
        End If
End Sub

Private Sub txtGrupoNome_LostFocus()
        txtGrupoNome.BackColor = IniColorLostFocus
End Sub

Private Sub txtLembreteUser_GotFocus()
        With txtLembreteUser
             .SelLength = txtLembreteUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLembreteUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabUser.Tab = 2
           butPathImagem.SetFocus
        End If
End Sub

Private Sub txtLembreteUser_LostFocus()
        txtLembreteUser.BackColor = IniColorLostFocus
End Sub

Private Sub txtLoginUser_Change()
        SSTabUser.TabEnabled(1) = Len(txtLoginUser.Text) > 0
        SSTabUser.TabEnabled(2) = Len(txtLoginUser.Text) > 0
End Sub

Private Sub txtLoginUser_GotFocus()
        With txtLoginUser
             .SelLength = txtLoginUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLoginUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("LoginUser", SSTabPermissions.Tab) Then txtSenhaUser.SetFocus
        End If
End Sub

Private Sub txtLoginUser_LostFocus()
        txtLoginUser.BackColor = IniColorLostFocus
End Sub

Private Sub txtNomeUser_GotFocus()
        With txtNomeUser
             .SelLength = txtNomeUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNomeUser_KeyPress(KeyAscii As Integer)
        
        If KeyAscii = vbKeyReturn Then
           If FPermission("NomeUser", SSTabPermissions.Tab) Then txtLoginUser.SetFocus
        End If
End Sub

Private Sub txtNomeUser_LostFocus()
        txtNomeUser.BackColor = IniColorLostFocus
End Sub

Private Sub txtPathFotoUser_Change()
        If Trim(txtPathFotoUser.Text) <> vbNullString Then
           If Dir(txtPathFotoUser.Text) = vbNullString Then
              'S_ErroBox "Imagem não encontrada...", _
              '         "Não existe nenhuma imagem encontrada no caminho informado (" & txtPathFotoUser.Text & ").", _
              '         "Sem Imagem..."

              Exit Sub
           Else
              ImageFotoUser.Picture = LoadPicture(txtPathFotoUser.Text)
           End If
        End If
End Sub

Private Sub txtQuantidadeUser_GotFocus()
        With txtQuantidadeUser
             .SelLength = txtQuantidadeUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadeUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("QuantidadeUser", SSTabPermissions.Tab) Then cheBloqueioUser.SetFocus
        End If
End Sub

Private Sub txtQuantidadeUser_LostFocus()
        txtQuantidadeUser.BackColor = IniColorLostFocus
End Sub

Private Sub txtRepeteUser_GotFocus()
        With txtRepeteUser
             .SelLength = txtRepeteUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtRepeteUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("RepeteUser", SSTabPermissions.Tab) Then actExpiracaoUser.SetFocus
        End If
End Sub

Private Sub txtRepeteUser_LostFocus()
        txtRepeteUser.BackColor = IniColorLostFocus
End Sub

Private Sub txtSenhaUser_Change()
        PicturePermission.Top = 840
        PicturePermission.Left = 0
        PicturePermission.Visible = True
End Sub

Private Sub txtSenhaUser_GotFocus()
        With txtSenhaUser
             .SelLength = txtSenhaUser.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSenhaUser_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FPermission("SenhaUser", SSTabPermissions.Tab) Then txtRepeteUser.SetFocus
        End If
End Sub

Private Sub txtSenhaUser_LostFocus()
        txtSenhaUser.BackColor = IniColorLostFocus
        PicturePermission.Visible = False
End Sub
