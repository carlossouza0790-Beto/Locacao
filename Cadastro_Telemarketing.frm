VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Movimento_CadastroTelemarketing 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Telemarketing"
   ClientHeight    =   8325
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14415
   Icon            =   "Cadastro_Telemarketing.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   14415
   Begin VB.Frame FrameAGendamento 
      Caption         =   "Agendamento"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   5895
      Left            =   240
      TabIndex        =   47
      Top             =   8520
      Visible         =   0   'False
      Width           =   12015
      Begin VB.TextBox TxtDescricaoAviso 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Left            =   1560
         MaxLength       =   255
         TabIndex        =   48
         Top             =   1440
         Width           =   5895
      End
      Begin rdActiveDate.ActiveDate ActDataAviso 
         Height          =   315
         Left            =   1560
         TabIndex        =   49
         Top             =   720
         Width           =   1545
         _ExtentX        =   2725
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   10
         Left            =   7920
         TabIndex        =   52
         ToolTipText     =   "Sair do Agendamento"
         Top             =   1680
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
         Caption         =   "      Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Telemarketing.frx":08CA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   11
         Left            =   7920
         TabIndex        =   53
         ToolTipText     =   "Confirmar Agendamento"
         Top             =   720
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
         Caption         =   "Agendar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Telemarketing.frx":0A29
         BackColor       =   14215660
      End
      Begin VB.Image Image1 
         Height          =   720
         Left            =   120
         Picture         =   "Cadastro_Telemarketing.frx":130B
         Top             =   600
         Width           =   720
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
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
         Left            =   1560
         TabIndex        =   51
         Top             =   480
         Width           =   480
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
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
         Left            =   1560
         TabIndex        =   50
         Top             =   1200
         Width           =   930
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7575
      Left            =   240
      TabIndex        =   19
      Top             =   0
      Width           =   12285
      _ExtentX        =   21669
      _ExtentY        =   13361
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabMaxWidth     =   4
      ForeColor       =   16711680
      TabCaption(0)   =   "Telemarketing"
      TabPicture(0)   =   "Cadastro_Telemarketing.frx":2FD5
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameEmpresas(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Contatos"
      TabPicture(1)   =   "Cadastro_Telemarketing.frx":2FF1
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame1"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameEmpresas 
         Caption         =   "Telemarketing"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   6975
         Index           =   0
         Left            =   -74880
         TabIndex        =   20
         Top             =   120
         Width           =   12015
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
            Left            =   4800
            MaxLength       =   20
            TabIndex        =   27
            Top             =   360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtIDTelemarketing 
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
            Left            =   3720
            Locked          =   -1  'True
            TabIndex        =   26
            Top             =   360
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtTelefone 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   80
            TabIndex        =   25
            Top             =   1440
            Width           =   8055
         End
         Begin VB.TextBox txtNome 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   100
            TabIndex        =   24
            Top             =   720
            Width           =   8055
         End
         Begin VB.TextBox txtContato 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   23
            Top             =   1080
            Width           =   8055
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   1020
            Left            =   1680
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   22
            Top             =   2520
            Width           =   8055
         End
         Begin VB.TextBox txtEmail 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1680
            MaxLength       =   80
            TabIndex        =   21
            Top             =   1800
            Width           =   8055
         End
         Begin SimpleCombo.Combo comRepresentante 
            Height          =   315
            Left            =   1680
            TabIndex        =   28
            Top             =   2160
            Width           =   8055
            _ExtentX        =   14208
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
         Begin VB.Label lblCompany 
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
            Index           =   5
            Left            =   360
            TabIndex        =   34
            Top             =   2520
            Width           =   1260
         End
         Begin VB.Label lblCompany 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Telefones:"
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
            Left            =   570
            TabIndex        =   33
            Top             =   1440
            Width           =   1050
         End
         Begin VB.Label lblCompany 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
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
            ForeColor       =   &H00800000&
            Height          =   240
            Index           =   4
            Left            =   735
            TabIndex        =   32
            Top             =   1080
            Width           =   885
         End
         Begin VB.Label lblCompany 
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
            TabIndex        =   31
            Top             =   720
            Width           =   705
         End
         Begin VB.Label lblCompany 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "E-mail:"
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
            Left            =   930
            TabIndex        =   30
            Top             =   1800
            Width           =   690
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Representante:"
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
            Index           =   107
            Left            =   120
            TabIndex        =   29
            Top             =   2160
            Width           =   1530
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Contatos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   7095
         Left            =   120
         TabIndex        =   35
         Top             =   120
         Width           =   12015
         Begin VB.TextBox txtIDDialogo 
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
            Left            =   5400
            Locked          =   -1  'True
            TabIndex        =   55
            Top             =   1440
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtDialogo 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Height          =   765
            Left            =   120
            MaxLength       =   600
            MultiLine       =   -1  'True
            TabIndex        =   36
            ToolTipText     =   "Informar o dialogo com o cliente."
            Top             =   480
            Width           =   11775
         End
         Begin SimpleCombo.Combo ComMotivo 
            Height          =   315
            Left            =   120
            TabIndex        =   39
            Top             =   2160
            Width           =   11775
            _ExtentX        =   20770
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
         Begin SimpleCombo.Combo ComResultado 
            Height          =   315
            Left            =   6960
            TabIndex        =   38
            Top             =   1560
            Width           =   4935
            _ExtentX        =   8705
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
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridTelemarketing 
            Height          =   3615
            Left            =   120
            TabIndex        =   46
            ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
            Top             =   3240
            Width           =   11820
            _ExtentX        =   20849
            _ExtentY        =   6376
            _Version        =   393216
            FixedCols       =   0
            BackColorFixed  =   8421504
            ForeColorFixed  =   12582912
            BackColorSel    =   16777215
            FocusRect       =   2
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   13
            Left            =   9720
            TabIndex        =   40
            ToolTipText     =   "Gravar ou Alterar um Dialogo"
            Top             =   2520
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   1296
            Caption         =   "Gravar Dialogo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Cadastro_Telemarketing.frx":300D
            BackColor       =   14215660
            ForeColor       =   15202555
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   14
            Left            =   7440
            TabIndex        =   41
            ToolTipText     =   "Exclusão de Dialogo"
            Top             =   2520
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1296
            Caption         =   "Excluir Dialogo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Cadastro_Telemarketing.frx":345F
            BackColor       =   14215660
            ForeColor       =   15202555
         End
         Begin rdActiveDate.ActiveDate ActDataDialogo 
            Height          =   315
            Left            =   120
            TabIndex        =   37
            Top             =   1560
            Width           =   1545
            _ExtentX        =   2725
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
         Begin VB.Label LabelOperacao 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   0
            Left            =   120
            TabIndex        =   56
            Top             =   1320
            Width           =   555
         End
         Begin VB.Label LabelOperacao 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Resultante:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   5
            Left            =   6960
            TabIndex        =   45
            Top             =   1320
            Width           =   1260
         End
         Begin VB.Label LabelOperacao 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Linha de dialogo:                             (Pressione TAB para sair do campo de diálogo.)      "
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   4
            Left            =   120
            TabIndex        =   44
            Top             =   240
            Width           =   8760
         End
         Begin VB.Label LabelOperacao 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Histórico do dialogo:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   3
            Left            =   120
            TabIndex        =   43
            Top             =   2880
            Width           =   2385
         End
         Begin VB.Label LabelOperacao 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Motivo:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   240
            Index           =   7
            Left            =   120
            TabIndex        =   42
            Top             =   1920
            Width           =   1110
         End
      End
   End
   Begin VB.PictureBox piclogo 
      Height          =   375
      Left            =   120
      Picture         =   "Cadastro_Telemarketing.frx":3779
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   18
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   120
      ScaleHeight     =   255
      ScaleWidth      =   8055
      TabIndex        =   11
      Top             =   7920
      Width           =   8055
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Esc_Sair"
         Height          =   195
         Index           =   11
         Left            =   6660
         TabIndex        =   17
         ToolTipText     =   "Encerra a janela de lançamento."
         Top             =   0
         Width           =   630
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   9
         Left            =   5220
         Picture         =   "Cadastro_Telemarketing.frx":23FC3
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
         TabIndex        =   16
         ToolTipText     =   "Limpa as campos para um novo lançamento."
         Top             =   0
         Width           =   660
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   0
         Left            =   4020
         Picture         =   "Cadastro_Telemarketing.frx":2A259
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
         TabIndex        =   15
         ToolTipText     =   "Grava ou Altera um lançamento."
         Top             =   0
         Width           =   750
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   7
         Left            =   2820
         Picture         =   "Cadastro_Telemarketing.frx":2A69B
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
         TabIndex        =   14
         ToolTipText     =   "Exclui um Lançamento."
         Top             =   0
         Width           =   735
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   6
         Left            =   1380
         Picture         =   "Cadastro_Telemarketing.frx":2C7C5
         Stretch         =   -1  'True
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
         TabIndex        =   13
         ToolTipText     =   "Abre a janela de pesquisa."
         Top             =   0
         Width           =   915
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   5
         Left            =   0
         Picture         =   "Cadastro_Telemarketing.frx":2D607
         Top             =   -360
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F4_Relatórios"
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   12
         ToolTipText     =   "Abre as opçõe de relatórios."
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6255
      Left            =   12720
      ScaleHeight     =   6255
      ScaleWidth      =   1815
      TabIndex        =   0
      Top             =   120
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Relatório"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Telemarketing.frx":33219
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   2
         ToolTipText     =   "Pesquisa"
         Top             =   1920
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Telemarketing.frx":33416
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Exclusão de Telemarketing"
         Top             =   2640
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Cadastro_Telemarketing.frx":3361F
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Gravar ou Alterar um Telemarketing"
         Top             =   4080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Cadastro_Telemarketing.frx":33806
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Incluir um novo Telemarketing"
         Top             =   4800
         Width           =   1575
         _ExtentX        =   2778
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
         Picture         =   "Cadastro_Telemarketing.frx":33991
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Sair do cadastro de Telemarketing"
         Top             =   5640
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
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
         Picture         =   "Cadastro_Telemarketing.frx":33B75
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   7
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
         Picture         =   "Cadastro_Telemarketing.frx":33D69
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   8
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
         Picture         =   "Cadastro_Telemarketing.frx":33F41
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   9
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
         Picture         =   "Cadastro_Telemarketing.frx":3414A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   10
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
         Picture         =   "Cadastro_Telemarketing.frx":34356
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   12
         Left            =   0
         TabIndex        =   54
         ToolTipText     =   "Agendamento"
         Top             =   3360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1085
         Caption         =   "Agendar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Telemarketing.frx":34530
         BackColor       =   14215660
         ForeColor       =   15202555
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   12120
      TabIndex        =   57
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
      Picture         =   "Cadastro_Telemarketing.frx":34744
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "Movimento_CadastroTelemarketing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstTelemarketing As New ADODB.Recordset
Dim rstAgendamento As New ADODB.Recordset
Dim SqlViewAgendamento As String
Dim SqlViewTelemarketing As String
Dim VersaoWin As String
Dim CountControl As Integer
Dim LiTelemarketingID As ListItem

Private Sub SCombos()

        Dim cmdCombos As New ADODB.Command
        Dim rstCombos As New ADODB.Recordset

        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_Representante"
        Set rstCombos = cmdCombos.Execute(, Array(EmpresaID), adCmdStoredProc)
       
        With rstCombos
            If .RecordCount > 0 Then
               .MoveLast: .MoveFirst
               comRepresentante.DataArray = .GetRows(.RecordCount)
            End If
            .Close
            Set rstCombos = Nothing
        End With
                
                
        rstCombos.Open "Pesquisa_Motivo", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComMotivo.DataArray = .GetRows(.RecordCount)
             Else
                ComMotivo.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
        S_Message "Carregando resultados..."
        
        rstCombos.Open "Pesquisa_Resultado", CnnConexao, adOpenKeyset, adCmdTable
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast
                .MoveFirst
                ComResultado.DataArray = .GetRows(.RecordCount)
             Else
                ComResultado.DataArray = Empty
             End If
             .Close
             Set rstCombos = Nothing
        End With
        
                             
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
          On Error Resume Next
          With rstTelemarketing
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
        On Error Resume Next
        rstAgendamento.Close
        rstTelemarketing.Close
        Unload Me
End Sub

Private Function FTelemarketing(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "ID_Telemarketing"
                    If Trim(txtIDTelemarketing.Text) = 0 Then
                        S_ErroBox "Não há nenhum Cadastro de Telemarketing ativo para gravar dialogo...", _
                                  "Carregue um Telemarketing cadastrado...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               
               Case "Representante"
                    If Trim(comRepresentante.id) = 0 Then
                        S_ErroBox "Campo Vazio...", _
                                  "O campo Representante não pode ficar vazio...", _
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
              
               Case "Dialogo"
                    If Trim(txtDialogo.Text) = vbNullString Then
                          S_ErroBox "Não foi informado o dialogo com o cliente", _
                                    "Informar Dialogo.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
               Case "Resultado"
                    If Trim(ComResultado.Text) = vbNullString Then
                          S_ErroBox "Não foi informado o resultado do dialogo", _
                                    "Informar Resultado.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
               Case "Motivo"
                    If Trim(ComMotivo.id) = 0 Then
                          S_ErroBox "Não foi informado o motivo do resultado do dialogo", _
                                    "Informar motivo.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
        End Select
        
        If Not Flag Then
                Select Case aField
                       Case "ID_Telemarketing":
                       Case "Representante": comRepresentante.SetFocus
                       Case "Nome": txtNome.SetFocus
                       Case "Dialogo": txtDialogo.SetFocus
                       Case "Resultado": ComResultado.SetFocus
                       Case "Motivo": ComMotivo.SetFocus
                End Select
        End If
        
        FTelemarketing = Flag
End Function

Private Sub SToLastRegister()
        F_NavigateRegister rstTelemarketing, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstTelemarketing, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstTelemarketing, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstTelemarketing, MOVE_FIRST, Me
        SToLoad
End Sub
               
Private Sub SToReport()
        S_Reports "rptTelemarketing.rpt", "Cadastro_Telemarketing", cOpcaoDireta, IIf(Trim(txtIDTelemarketing.Text) = vbNullString, 0, txtIDTelemarketing.Text)
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Cadastro_Telemarketing|ID_Telemarketing/Nome|ID_Telemarketing/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        Dim Flag As Boolean
        Dim MessageNow As String
        
        If Trim(txtIDTelemarketing.Text) = vbNullString Then
           S_ErroBox "Sem Telemarketing ativo...", _
                     "Para poder excluir é necessário que o Telemarketing esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSTExclude
        End If
        MessageNow = "Deseja realmente Excluir este Telemarketing?"
        
        If MsgBox(MessageNow, vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
                        
            If F_ExcludeRegister("Cadastro_Telemarketing", txtIDTelemarketing.Text, "Telemarketing") Then
               MsgBox "Exclusão da Telemarketing concluida com sucesso...", vbExclamation, "Exclusão de Registro"
               rstTelemarketing.Requery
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


Private Sub SToSave()
        On Error GoTo errGoSToSave

        Dim IDTelemarketing As Integer
        Dim FlagAll As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FTelemarketing("Nome") Then GoTo GoSToSave
                   
        S_Message "Gravando Telemarketing..."
                With rstTelemarketing
                     If Trim(txtIDTelemarketing.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Telemarketing=" & txtIDTelemarketing.Text
                           If Not .EOF Then
                              If MsgBox("Deseja alterar o Telemarketing?", _
                                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                 "Pedido de Alteração...") = vbNo Then
                                 GoTo GoSToSave
                              End If
                           End If
                      End If
                        
                      !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                      !Contato = IIf(Trim(txtContato.Text) = vbNullString, Null, txtContato.Text)
                      !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                      !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                      !ID_Representante = comRepresentante.id
                      !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                      If IsNull(!DataCadastro) Then !DataCadastro = Date
                      .Update
                      
                      txtIDTelemarketing.Text = !ID_Telemarketing
                End With
                
                        
                MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
               SPosicionamento
                        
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
Private Sub SToSaveDialogo()
        Dim a As Integer
        Dim IDClienteE As Long
        Dim xContaVendas As Integer
        Dim Alterou As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                        If Not FTelemarketing("Operador") Then Exit Sub
                        If Not FTelemarketing("Cliente") Then Exit Sub
                        If Not FTelemarketing("Dialogo") Then Exit Sub
                        If Not FTelemarketing("Resultado") Then Exit Sub
                        If Not FTelemarketing("Motivo") Then Exit Sub
                        
        S_Message "Gravando..."
                     With rstAgendamento
                        If Trim(txtIDDialogo.Text) = vbNullString Then
                           .AddNew
                        Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_TelemarketingAgendamento =" & txtIDDialogo.Text
                           If Not .EOF Then
                              If MsgBox("Este lançamento já existe. Deseja altera-lo ?", _
                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Alterou = True
                            Else
                               .AddNew
                            End If
                        End If
                        
                        !ID_Representante = comRepresentante.id
                        !ID_Telemarketing = txtIDTelemarketing.Text
                        !ID_Resultado = ComResultado.id
                        !ID_Motivo = ComMotivo.id
                        !DataAviso = Date
                        !Descricao = txtDialogo.Text
                        
                       
                        !DataCadastro = Date
                        .Update
                      
                        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        SToNewDialogo
                        SToLoadTelemarketing
                        txtDialogo.SetFocus
                   End With
GoSToSave:
          S_EndOFMessage

End Sub

Private Sub StoSaveAgendamento()
        Dim a As Integer
        Dim IDClienteE As Long
        Dim xContaVendas As Integer
        Dim Alterou As Boolean
        

        
        Let SqlViewAgendamento = "Select * From  Movimento_TelemarketingAgendamento " & _
                                   "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
        rstAgendamento.Open SqlViewAgendamento, CnnConexao, adOpenKeyset, adCmdTable
        S_Message "Consistindo os dados para gravação..."
                         If Not FTelemarketing("ID_Telemarketing") Then Exit Sub
                        If Not FTelemarketing("Operador") Then Exit Sub
                        If Not FTelemarketing("Cliente") Then Exit Sub
                        If Not FTelemarketing("Representante") Then Exit Sub
                        
        S_Message "Gravando..."
                     With rstAgendamento
                        If Trim(txtAutomatico.Text) = vbNullString Then
                           .AddNew
                        Else
                           If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_TelemarketingAgendamento =" & txtAutomatico.Text
                           If Not .EOF Then
                              If MsgBox("Este Lançamento já existe. Deseja altera-lo ?", _
                                            vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                                            "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                               Alterou = True
                            Else
                               .AddNew
                            End If
                        End If
                        !ID_Telemarketing = txtIDTelemarketing.Text
                        !DataAviso = ActDataAviso.Text
                        !ID_Representante = comRepresentante.id
                        !ID_Cliente = txtIDTelemarketing.Text
                        !Descricao = IIf(TxtDescricaoAviso.Text = vbNullString, Null, TxtDescricaoAviso.Text)
                        !DataCadastro = Date
                        .Update
                        .Close
                        Set rstAgendamento = Nothing
                   End With
                   MsgBox "Agendamento feito com sucesso...", vbOKOnly, "Agendamento Telemarketing"
                  
                   SToLoadTelemarketing
                   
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
                 comRepresentante.id = 0
                 ComResultado.id = 0
                 ComMotivo.id = 0
                 
                 
                 txtNome.SetFocus
                 S_ShotCutKeyBaseboard rstTelemarketing.AbsolutePosition, rstTelemarketing.RecordCount, Me
                        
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
Private Sub SToNewDialogo()
        On Error GoTo errGoSToNewDialogo
        ActDataDialogo.Text = vbNullString
        txtDialogo.Text = vbNullString
        comRepresentante.id = 0
        ComResultado.id = 0
        ComMotivo.id = 0
        txtDialogo.SetFocus
                        
        S_EndOFMessage
        Exit Sub
        
errGoSToNewDialogo:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
       ' on error GoTo errGoSToLoad

        SToNew
                    
        With rstTelemarketing
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDTelemarketing.Text = !ID_Telemarketing
                        If Not IsNull(!Nome) Then txtNome.Text = !Nome
                        If Not IsNull(!Contato) Then txtContato.Text = !Contato
                        If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                        If Not IsNull(!email) Then txtEmail.Text = !email
                        If Not IsNull(!ID_Representante) Then comRepresentante.id = !ID_Representante
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
        End With
        SToLoadTelemarketing
        
GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub
Private Sub SToLoadTelemarketing()
'        on error GoTo errGoSToLoad

        Dim rstTelemarketingCliente As New ADODB.Recordset
        Dim cmdTelemarketingCliente As New ADODB.Command
        
        Set cmdTelemarketingCliente.ActiveConnection = CnnConexao
            cmdTelemarketingCliente.CommandText = "SP_ReturnTelemarketingAgenda"
        Set rstTelemarketingCliente = cmdTelemarketingCliente.Execute(, txtIDTelemarketing.Text, adCmdStoredProc)
        STitleTelemarketing
        With rstTelemarketingCliente
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                                 
                                 MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Rows - 1, 0) = !ID_TelemarketingMovimento
                                 MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Rows - 1, 1) = IIf(IsNull(!Data), vbNullString, !Data)
                                 MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Rows - 1, 2) = IIf(IsNull(!Dialogo), vbNullString, !Dialogo)
                                 MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Rows - 1, 3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                 MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Rows - 1, 4) = IIf(IsNull(!Resultado), vbNullString, !Resultado)
                                 MSHFlexGridTelemarketing.AddItem vbNullString
                                 .MoveNext
                Loop
                .Close
                Set rstTelemarketingCliente = Nothing
                Set cmdTelemarketingCliente = Nothing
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
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub ActDataAviso_GotFocus()
        ActDataAviso.SelLength = Len(ActDataAviso.Text)
        ActDataAviso.BackColor = IniColorGoFocus
End Sub

Private Sub ActDataAviso_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then TxtDescricaoAviso.SetFocus
End Sub

Private Sub ActDataAviso_LostFocus()
        ActDataAviso.BackColor = IniColorLostFocus
End Sub



Private Sub ActDataDialogo_GotFocus()
        'ActDataDialogo.SelLength = ActDataDialogo.MaxLength
        ActDataDialogo.BackColor = IniColorGoFocus
End Sub

Private Sub ActDataDialogo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComResultado.SetFocus
End Sub

Private Sub ActDataDialogo_LostFocus()
         ActDataDialogo.BackColor = IniColorLostFocus
End Sub

Private Sub ComMotivo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSaveDialogo
End Sub

Private Sub comRepresentante_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub ComResultado_KeyPress(KeyAscii As Integer)
            If KeyAscii = vbKeyReturn Then ComMotivo.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select
End Sub

Private Sub Form_Load()
               
        S_Message "Acionando Janela de Telemarketing..."
                  Let VersaoWin = "V1.0.0.0 - Cadastro de Telemarketing"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Me.Top = 60
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Telemarketing") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewTelemarketing = "Select * from Cadastro_Telemarketing " & _
                                       "Where ((Cadastro_Telemarketing.FlagExclusao)=False) " & _
                                       "Order By Cadastro_Telemarketing.Nome"
         
        Let SqlViewAgendamento = "Select * From  Movimento_TelemarketingAgendamento " & _
                                   "Where Movimento_TelemarketingAgendamento.FlagExclusao =False"
                                   
        rstAgendamento.Open SqlViewAgendamento, CnnConexao, adOpenKeyset, adCmdTable
        
        Set rstTelemarketing = CreateObject("ADODB.RecordSet")
        Set rstTelemarketing.ActiveConnection = CnnConexao
        rstTelemarketing.Open SqlViewTelemarketing, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  SCombos
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstTelemarketing.AbsolutePosition, rstTelemarketing.RecordCount, Me
        
        S_Message "Posicionamento de registro..."
                  SToLoad
       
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
        rstTelemarketing.Close
        Set rstTelemarketing = Nothing
End Sub


Private Sub STitleTelemarketing()
        With MSHFlexGridTelemarketing
                .Clear: .Rows = 2: .Cols = 5: .Row = 0
                .Col = 0: .ColWidth(0) = 0
                .Col = 1: .Text = "Data": .ColWidth(1) = 1200: .ColAlignment(1) = flexAlignLeftCenter
                .Col = 2: .Text = "Dialogo": .ColWidth(2) = 5180: .ColAlignment(2) = flexAlignLeftCenter
                .Col = 3: .Text = "Motivo": .ColWidth(3) = 4180: .ColAlignment(3) = flexAlignLeftCenter
                .Col = 4: .Text = "Resultado": .ColWidth(4) = 1200: .ColAlignment(4) = flexAlignLeftCenter
                .Row = 1: .Col = 2
       End With

End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               'Case 14: SToExcludeDialogo
               Case 13: SToSaveDialogo
               Case 12: FrameAGendamento.Visible = True: FrameAGendamento.Top = 1560: ActDataAviso.SetFocus
               Case 11: StoSaveAgendamento
               Case 10: FrameAGendamento.Visible = False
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



Private Sub MSHFlexGridTelemarketing_Click()
       S_ToMarkActiveCell MSHFlexGridTelemarketing.Col, MSHFlexGridTelemarketing.Row, MSHFlexGridTelemarketing
End Sub

Private Sub MSHFlexGridTelemarketing_DblClick()
        Dim rstTelemarketingLancamento As New ADODB.Recordset
        Dim cmdTelemarketingLancamento As New ADODB.Command
        txtIDDialogo.Text = MSHFlexGridTelemarketing.TextMatrix(MSHFlexGridTelemarketing.Row, 0)
        
        Set cmdTelemarketingLancamento.ActiveConnection = CnnConexao
            cmdTelemarketingLancamento.CommandText = "SP_ReturnTelemarketingLancamento"
        Set rstTelemarketingLancamento = cmdTelemarketingLancamento.Execute(, txtIDDialogo.Text, adCmdStoredProc)
        With rstTelemarketingLancamento
             If .RecordCount > 0 Then .MoveFirst
             Do While Not .EOF
                      txtDialogo.Text = IIf(!Dialogo = vbNullString, Null, !Dialogo)
                      ActDataAviso.Text = IIf(!DataAviso = vbNullString, Null, !DataAviso)
                      ComResultado.Text = IIf(!Resultado = vbNullString, Null, !Resultado)
                      ComMotivo.id = !ID_Motivo
                      .MoveNext
            Loop
            .Close
            Set rstTelemarketingLancamento = Nothing
            Set cmdTelemarketingLancamento = Nothing
        End With
End Sub



Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Telemarketing..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   With rstTelemarketing
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Telemarketing=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                   End With
                End If
                        
        S_EndOFMessage
End Sub


Private Sub txtContato_GotFocus()
        With txtContato
            .SelLength = txtContato.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtTelefone.SetFocus
End Sub

Private Sub txtContato_LostFocus()
        txtContato.BackColor = IniColorLostFocus
End Sub

Private Sub TxtDescricaoAviso_GotFocus()
        TxtDescricaoAviso.SelLength = TxtDescricaoAviso.MaxLength
        TxtDescricaoAviso.BackColor = IniColorGoFocus
End Sub

Private Sub TxtDescricaoAviso_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(11).SetFocus
End Sub

Private Sub TxtDescricaoAviso_LostFocus()
        TxtDescricaoAviso.BackColor = IniColorLostFocus
End Sub
Private Sub txtDialogo_GotFocus()
        txtDialogo.SelLength = txtDialogo.MaxLength
        txtDialogo.BackColor = IniColorGoFocus
End Sub

Private Sub txtDialogo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyTab Then ActDataDialogo.SetFocus
End Sub


Private Sub txtDialogo_LostFocus()
        txtDialogo.BackColor = IniColorLostFocus
End Sub

Private Sub txtEmail_GotFocus()
        With txtNome
             .SelLength = txtNome.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then comRepresentante.SetFocus
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " - " & txtNome.Text
        S_LockButton Me, True
End Sub

Private Sub txtNome_GotFocus()
        With txtNome
             .SelLength = txtNome.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FTelemarketing("Nome") Then
              If Trim(txtIDTelemarketing.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstTelemarketing
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
                                 End If
                          End With
                 S_EndOFMessage
              End If
              txtContato.SetFocus
           End If
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacao_GotFocus()
        With txtObservacao
            .SelLength = txtObservacao.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone_GotFocus()
        With txtTelefone
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
        txtTelefone.BackColor = IniColorLostFocus
End Sub
