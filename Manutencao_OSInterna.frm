VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ManutencaoOSInterna 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ordem de Serviço Interna"
   ClientHeight    =   8355
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17625
   Icon            =   "Manutencao_OSInterna.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   17625
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7455
      Left            =   15960
      ScaleHeight     =   7455
      ScaleWidth      =   1575
      TabIndex        =   55
      Top             =   120
      Width           =   1575
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   870
         TabIndex        =   56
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
         Picture         =   "Manutencao_OSInterna.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   870
         TabIndex        =   57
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
         Picture         =   "Manutencao_OSInterna.frx":3CD2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   58
         ToolTipText     =   "Imprimir Ordem de Serviço"
         Top             =   1320
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":3EDB
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   59
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":40D8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   60
         ToolTipText     =   "Exclusão da Ordem de Serviço"
         Top             =   2760
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":42E1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   61
         ToolTipText     =   "Gravar ou Alterar Ordem de Serviço"
         Top             =   3480
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":44C8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   62
         ToolTipText     =   "Incluir uma nova Ordem de Serviço"
         Top             =   4200
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":4653
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   63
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
         Picture         =   "Manutencao_OSInterna.frx":47ED
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   64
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
         Picture         =   "Manutencao_OSInterna.frx":49F9
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   65
         ToolTipText     =   "Sair da Ordem de Serviço"
         Top             =   5640
         Width           =   1455
         _ExtentX        =   2566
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
         Picture         =   "Manutencao_OSInterna.frx":4BD3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   14
         Left            =   0
         TabIndex        =   78
         ToolTipText     =   "Encerrar a Ordem de Serviço"
         Top             =   4920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Encerrar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Manutencao_OSInterna.frx":4DC7
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin TabDlg.SSTab SSTabOrdemServico 
      Height          =   8175
      Left            =   240
      TabIndex        =   0
      Top             =   0
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   14420
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   -2147483627
      TabCaption(0)   =   "Ordem Serviço Interna"
      TabPicture(0)   =   "Manutencao_OSInterna.frx":4FBA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "cmdConsultaClientes"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Peças /Serviços"
      TabPicture(1)   =   "Manutencao_OSInterna.frx":4FD6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtTotalOS"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "txtTotalServicos"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "txtTotalPecas"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Frame7"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Frame8"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "LabelOrcamento(6)"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "LabelOrcamento(22)"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "LabelOrcamento(23)"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).ControlCount=   8
      Begin VB.TextBox txtTotalOS 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   315
         Left            =   -61080
         Locked          =   -1  'True
         MaxLength       =   150
         TabIndex        =   71
         ToolTipText     =   "Total de Peças"
         Top             =   7680
         Width           =   1455
      End
      Begin VB.TextBox txtTotalServicos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   315
         Left            =   -64440
         Locked          =   -1  'True
         MaxLength       =   150
         TabIndex        =   68
         ToolTipText     =   "Total de Serviço"
         Top             =   7680
         Width           =   1455
      End
      Begin VB.TextBox txtTotalPecas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   315
         Left            =   -62760
         Locked          =   -1  'True
         MaxLength       =   150
         TabIndex        =   67
         ToolTipText     =   "Total de Peças"
         Top             =   7680
         Width           =   1455
      End
      Begin VB.Frame Frame1 
         Height          =   7455
         Left            =   120
         TabIndex        =   34
         Top             =   420
         Width           =   15375
         Begin VB.TextBox txtIdEquipamento 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   240
            MaxLength       =   6
            TabIndex        =   77
            Top             =   3000
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   150
            TabIndex        =   73
            ToolTipText     =   "Descrição do Equipamento"
            Top             =   2640
            Width           =   1815
         End
         Begin VB.TextBox txtDefeitoApresentado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   900
            Left            =   240
            MaxLength       =   150
            TabIndex        =   43
            ToolTipText     =   "Descrição do Defeito"
            Top             =   3840
            Width           =   12855
         End
         Begin VB.TextBox txtDescricao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2520
            MaxLength       =   150
            TabIndex        =   42
            ToolTipText     =   "Descrição do Equipamento"
            Top             =   2640
            Width           =   8175
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   1980
            Left            =   240
            MultiLine       =   -1  'True
            TabIndex        =   41
            ToolTipText     =   "Observação"
            Top             =   5280
            Width           =   12855
         End
         Begin VB.TextBox txtIDOrdemServico 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   420
            Left            =   240
            MaxLength       =   6
            TabIndex        =   40
            Top             =   720
            Width           =   1575
         End
         Begin VB.CommandButton cmdConsultaEquipamento 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   2040
            Picture         =   "Manutencao_OSInterna.frx":4FF2
            Style           =   1  'Graphical
            TabIndex        =   39
            Top             =   2640
            Width           =   375
         End
         Begin VB.TextBox vrtAutomatico 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   1920
            MaxLength       =   6
            TabIndex        =   38
            Top             =   120
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Frame FrameFatura 
            Caption         =   "STATUS"
            ForeColor       =   &H00808080&
            Height          =   855
            Left            =   10800
            TabIndex        =   36
            Top             =   240
            Width           =   2295
            Begin VB.TextBox txtStatus 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   120
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   37
               ToolTipText     =   "Status da O.S."
               Top             =   360
               Width           =   2055
            End
         End
         Begin VB.TextBox vrtElaborado 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   10800
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   35
            ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
            Top             =   1440
            Width           =   2295
         End
         Begin rdActiveDate.ActiveDate actDataEmissao 
            Height          =   315
            Left            =   2385
            TabIndex        =   44
            Top             =   840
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
         Begin rdActiveDate.ActiveDate actDataPrevisao 
            Height          =   315
            Left            =   4440
            TabIndex        =   45
            Top             =   840
            Width           =   1785
            _ExtentX        =   3149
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
         Begin SimpleCombo.Combo cboMecanico 
            Height          =   315
            Left            =   240
            TabIndex        =   46
            Top             =   1560
            Width           =   6015
            _ExtentX        =   10610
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
         Begin SimpleCombo.Combo CboPatrimonio 
            Height          =   315
            Left            =   10800
            TabIndex        =   76
            Top             =   2640
            Width           =   2415
            _ExtentX        =   4260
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
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Patrimônio"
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
            Left            =   10800
            TabIndex        =   75
            Top             =   2400
            Width           =   1020
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição"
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
            Left            =   2520
            TabIndex        =   74
            Top             =   2400
            Width           =   960
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Defeito Apresentado"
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
            Left            =   240
            TabIndex        =   54
            Top             =   3600
            Width           =   2025
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Equipamento"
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
            Left            =   240
            TabIndex        =   53
            Top             =   2400
            Width           =   1260
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Observação"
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
            Left            =   240
            TabIndex        =   52
            Top             =   5040
            Width           =   1170
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Previsão entrega"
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
            Left            =   4455
            TabIndex        =   51
            Top             =   600
            Width           =   1665
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Data Emissão"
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
            Left            =   2430
            TabIndex        =   50
            Top             =   600
            Width           =   1320
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Ordem Serviço"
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
            Left            =   240
            TabIndex        =   49
            Top             =   480
            Width           =   1440
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            Caption         =   "Mecânico"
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
            Left            =   240
            TabIndex        =   48
            Top             =   1320
            Width           =   930
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Elaborado:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   240
            Index           =   33
            Left            =   10800
            TabIndex        =   47
            Top             =   1200
            Width           =   1185
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Peças"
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
         Height          =   3735
         Left            =   -74880
         TabIndex        =   17
         Top             =   3660
         Width           =   15255
         Begin VB.TextBox txtLinhaGridPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   80
            Top             =   1560
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2040
            TabIndex        =   24
            ToolTipText     =   "Descrição"
            Top             =   480
            Width           =   6375
         End
         Begin VB.CommandButton cmdPecas 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   1560
            Picture         =   "Manutencao_OSInterna.frx":6CEC
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtQuantidadePeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9480
            MaxLength       =   150
            TabIndex        =   22
            ToolTipText     =   "Quantidade"
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox txtValorUnitarioPeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   10440
            MaxLength       =   150
            TabIndex        =   21
            ToolTipText     =   "Valor Unitário"
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtValorTotalPeca 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   11880
            MaxLength       =   150
            TabIndex        =   20
            ToolTipText     =   "Valor Total"
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox txtCodigoPeca 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   19
            ToolTipText     =   "Codigo da Peça"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtEstoqueAtual 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Enabled         =   0   'False
            Height          =   300
            Left            =   8520
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   18
            ToolTipText     =   "Estoque Atual"
            Top             =   480
            Width           =   855
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPecas 
            Height          =   2655
            Left            =   120
            TabIndex        =   25
            Top             =   960
            Width           =   15015
            _ExtentX        =   26485
            _ExtentY        =   4683
            _Version        =   393216
            FixedCols       =   0
            FocusRect       =   2
            ScrollBars      =   2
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   12
            Left            =   13440
            TabIndex        =   26
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   1085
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
            Picture         =   "Manutencao_OSInterna.frx":89E6
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   13
            Left            =   14280
            TabIndex        =   27
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   1085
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
            Picture         =   "Manutencao_OSInterna.frx":8EC0
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peça"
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
            Left            =   2040
            TabIndex        =   33
            Top             =   240
            Width           =   600
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde."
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
            Index           =   18
            Left            =   9480
            TabIndex        =   32
            Top             =   240
            Width           =   555
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Unitario"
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
            Index           =   19
            Left            =   10440
            TabIndex        =   31
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total"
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
            Index           =   20
            Left            =   11880
            TabIndex        =   30
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Codigo"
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
            Left            =   120
            TabIndex        =   29
            Top             =   240
            Width           =   660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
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
            Index           =   7
            Left            =   8520
            TabIndex        =   28
            Top             =   240
            Width           =   795
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Serviços a Executar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   3255
         Left            =   -74880
         TabIndex        =   2
         Top             =   420
         Width           =   15255
         Begin VB.TextBox txtLinhaGridServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   79
            Top             =   1560
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2160
            TabIndex        =   8
            ToolTipText     =   "Descrição do Serviço"
            Top             =   480
            Width           =   6255
         End
         Begin VB.TextBox txtQuantidadeServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   8520
            MaxLength       =   150
            TabIndex        =   7
            ToolTipText     =   "Quantidade"
            Top             =   480
            Width           =   1215
         End
         Begin VB.TextBox txtValorUnitarioServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   9840
            MaxLength       =   150
            TabIndex        =   6
            ToolTipText     =   "Valor Unitário"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtValorTotalServico 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   11400
            MaxLength       =   150
            TabIndex        =   5
            ToolTipText     =   "Valor Total"
            Top             =   480
            Width           =   1455
         End
         Begin VB.CommandButton cmdServico 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   1560
            Picture         =   "Manutencao_OSInterna.frx":9367
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtCodigoServico 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   120
            MaxLength       =   150
            TabIndex        =   3
            ToolTipText     =   "Codigo do Serviço"
            Top             =   480
            Width           =   1455
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridServicos 
            Height          =   2175
            Left            =   120
            TabIndex        =   9
            Top             =   960
            Width           =   15015
            _ExtentX        =   26485
            _ExtentY        =   3836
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   10
            Left            =   13320
            TabIndex        =   10
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   1085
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
            Picture         =   "Manutencao_OSInterna.frx":B061
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   11
            Left            =   14280
            TabIndex        =   11
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   1085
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
            Picture         =   "Manutencao_OSInterna.frx":B53B
            BackColor       =   14215660
            ForeColor       =   4210752
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde."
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
            Left            =   8520
            TabIndex        =   16
            Top             =   240
            Width           =   555
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Unitario"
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
            Left            =   9840
            TabIndex        =   15
            Top             =   240
            Width           =   1320
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total"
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
            Left            =   11400
            TabIndex        =   14
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Serviço"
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
            Left            =   2160
            TabIndex        =   13
            Top             =   240
            Width           =   735
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Codigo"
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
            Left            =   120
            TabIndex        =   12
            Top             =   240
            Width           =   660
         End
      End
      Begin VB.CommandButton cmdConsultaClientes 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   7200
         Picture         =   "Manutencao_OSInterna.frx":B9E2
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1500
         Width           =   375
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total O.S."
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
         Left            =   -61080
         TabIndex        =   72
         Top             =   7440
         Width           =   1020
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Serviço"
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
         Index           =   22
         Left            =   -64440
         TabIndex        =   70
         Top             =   7440
         Width           =   1320
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Peças"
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
         Index           =   23
         Left            =   -62760
         TabIndex        =   69
         Top             =   7440
         Width           =   1170
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   15960
      TabIndex        =   66
      Top             =   7680
      Width           =   1695
      _ExtentX        =   2990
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
      Picture         =   "Manutencao_OSInterna.frx":D6DC
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "ManutencaoOSInterna"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstOrdemServico As New ADODB.Recordset
Dim rstOrdemServicoItens As New ADODB.Recordset
Dim rstServicos As New ADODB.Recordset
Dim cmdServicos  As New ADODB.Command
Dim rstEquipamentos As New ADODB.Recordset
Dim cmdEquipamentos As New ADODB.Command
Dim rstPatrimonios As New ADODB.Recordset
Dim CmdPatrimonios As New ADODB.Command
Dim rstPecas As New ADODB.Recordset
Dim cmdOrdemServico As New ADODB.Command
Dim sqlOrdemServico As String
Dim IDManutencao, IDServico, IDPeca, IDEquipamento As Integer
Dim aDiaFatura() As Integer
Dim sqlUltimaFatura, sqlOrcamento, axUltimaFatura As String

Private Sub SCarregaPatrimonioOS(IDPatrimonio As Long)
        Let SqlView = "Select ID_Patrimonio, Patrimonio from Vendas_CadastroProdutosPatrimonio where ID_Patrimonio = " & IDPatrimonio
        Set rstPatrimonios = CreateObject("ADODB.Recordset")
        Set rstPatrimonios.ActiveConnection = CnnConexao
            rstPatrimonios.Open SqlView, , adOpenForwardOnly, adLockReadOnly
        With rstPatrimonios
             If .RecordCount > 0 Then
                 CboPatrimonio.DataArray = rstPatrimonios.GetRows(rstPatrimonios.RecordCount)
            End If
        End With
End Sub

Private Sub SCarregaPatrimonios(Silencio As Boolean)
        If txtIdEquipamento.Text = "" Then Exit Sub
        Set CmdPatrimonios.ActiveConnection = CnnConexao
            CmdPatrimonios.CommandText = "SPVendas_ReturnPatrimonioEquipamento"
        Set rstPatrimonios = CmdPatrimonios.Execute(, txtIdEquipamento.Text, adCmdStoredProc)
        If rstPatrimonios.RecordCount = 0 Then
                If Not Silencio Then
                        S_ErroBox "Este equipamento não tem patrimonio disponivel ou cadastrado", _
                                  "Verifique o cadastro do Equipamento", _
                                  "Validação de Campo..."
                End If
                Exit Sub
        Else

                rstPatrimonios.MoveLast: rstPatrimonios.MoveFirst
                CboPatrimonio.DataArray = rstPatrimonios.GetRows(rstPatrimonios.RecordCount)
                rstPatrimonios.Close
                Set rstPatrimonios = Nothing
                Set CmdPatrimonios = Nothing
        End If
End Sub
Private Sub SCalculoOrdemServico()
          On Error Resume Next
          
          Dim pContadorLoop As Currency
          txtTotalServicos.Text = "0,00"
          txtTotalPecas.Text = "0,00"
          With MSHFlexGridServicos
                For pContadorLoop = 1 To .Rows - 1
                    If .TextMatrix(pContadorLoop, 5) <> vbNullString Then
                         txtTotalServicos.Text = txtTotalServicos.Text + CDbl(.TextMatrix(pContadorLoop, 5))
                     End If
                Next
          End With

          With MSHFlexGridPecas
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 1) <> vbNullString Then
                         txtTotalPecas.Text = txtTotalPecas.Text + CDbl(.TextMatrix(pContadorLoop, 6))
                     End If
                Next
           End With
           txtTotalServicos.Text = Format(txtTotalServicos.Text, cMaskCurrency)
           txtTotalPecas.Text = Format(txtTotalPecas.Text, cMaskCurrency)
           txtTotalOS.Text = Format(CDbl(txtTotalServicos.Text) + CDbl(txtTotalPecas.Text), cMaskCurrency)
           S_EndOFMessage

End Sub
Private Sub StoInsertServico()
        If txtCodigoServico.Text = "" Or txtServico.Text = "" Or txtQuantidadeServico.Text = "" Or txtValorUnitarioServico.Text = "" Or txtValorTotalServico.Text = "" Then
              Exit Sub
        End If
        With MSHFlexGridServicos
                .Row = .Rows - 1
                .Col = 0: .Text = IDServico
                .Col = 1: .Text = txtCodigoServico.Text
                .Col = 2: .Text = txtServico.Text
                .Col = 3: .Text = IIf(IsNull(txtQuantidadeServico.Text), 0, txtQuantidadeServico.Text)
                .Col = 4: .Text = IIf(IsNull(txtValorUnitarioServico.Text), 0, Format(txtValorUnitarioServico.Text, cMaskCurrency))
                .Col = 5: .Text = IIf(IsNull(txtValorTotalServico.Text), 0, Format(txtValorTotalServico.Text, cMaskCurrency))
                .AddItem vbNullString
                .Row = .Rows - 1
        End With
        SToNewServico
End Sub
Private Sub StoInsertPeca()
         If txtCodigoPeca.Text = "" Or txtPeca.Text = "" Or txtQuantidadePeca.Text = "" Or txtValorUnitarioPeca.Text = "" Or txtValorTotalPeca.Text = "" Then
              Exit Sub
         End If
         With MSHFlexGridPecas
                .Row = .Rows - 1
                .Col = 0: .Text = IDPeca
                .Col = 1: .Text = txtCodigoPeca.Text
                .Col = 2: .Text = txtPeca.Text
                .Col = 3: .Text = IIf(IsNull(txtEstoqueAtual.Text), 0, txtEstoqueAtual.Text)
                .Col = 4: .Text = IIf(IsNull(txtQuantidadePeca.Text), 0, txtQuantidadePeca.Text)
                .Col = 5: .Text = IIf(IsNull(txtValorUnitarioPeca.Text), 0, Format(txtValorUnitarioPeca.Text, cMaskCurrency))
                .Col = 6: .Text = IIf(IsNull(txtValorTotalPeca.Text), 0, Format(txtValorTotalPeca.Text, cMaskCurrency))
                .AddItem vbNullString
                .Row = .Rows - 1
        End With
        SToNewPeca
End Sub

Private Sub SCombos()
        Dim rstCombos As New ADODB.Recordset
        Dim cmdCombos As New ADODB.Command
        Set cmdCombos.ActiveConnection = CnnConexao
            cmdCombos.CommandText = "Pesquisa_Mecanicos"
        Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
        With rstCombos
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                cboMecanico.DataArray = .GetRows(.RecordCount)
             End If
             .Close
             Set rstCombos = Nothing
             Set cmdCombos = Nothing
        End With
    
        S_EndOFMessage

End Sub
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "OrdemServiço"
                .Show
        End With
        S_EndOFMessage
End Sub
Private Function FOrdemServico(argString As String) As Boolean
          Dim Flag As Boolean
          Let Flag = True
          Select Case argString
                 Case "DataEmissao"
                     If actDataEmissao.Text = "" Then
                         S_ErroBox "O Data da Ordem de Serviço não foi informada.", _
                                   "É necessário informar a Data para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Mecanico"
                      If cboMecanico.id = 0 Then
                         S_ErroBox "O Mecânico não foi informado.", _
                                   "É necessário informar o Mecânico para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Equipamento"
                     If txtEquipamento.Text = "" Then
                         S_ErroBox "O Equipamento não foi informado.", _
                                   "É necessário informar um Equipamento cadastrado para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Patrimonio"
                      If CboPatrimonio.id = 0 Then
                         S_ErroBox "O Patrimonio não foi informado.", _
                                   "É necessário informar o Patrimonio para a manutenção.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                 Case "Defeito"
                      If txtDefeitoApresentado.Text = vbNullString Then
                        S_ErroBox "O defeito não foi informado...", _
                                  "É necessário informar o defeito para a manutenção.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
          End Select
          Select Case argString
                    Case "Data": actDataEmissao.SetFocus
                    Case "Mecanico": cboMecanico.SetFocus
                    'Case "Equipamento":  txtEquipamento.SetFocus
                    Case "Defeito": txtDefeitoApresentado.SetFocus
                    Case "Patrimonio": If CboPatrimonio.id = 0 Then CboPatrimonio.SetFocus
          End Select

          FOrdemServico = Flag
          S_EndOFMessage
End Function

Private Sub SToSave(Arg As Boolean)

        On Error GoTo errGoSToSave
       
        Dim DataExpirar As Date

        If txtStatus.Text = "FATURADA" Then
                MsgBox "Esta Ordem de Serviço já foi Faturada. " & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        If txtStatus.Text = "ENCERRADA" Then
                MsgBox "Esta Ordem de Serviço já Encerrada. " & vbCrLf & vbCrLf & "Não pode ser mais alterado.", vbCritical, "Verificação de Dados"
                Exit Sub
        End If
        

        Dim CountDetalhes As Integer
        Dim InclusaoOrcamento As Boolean

        S_Message "Consistencia dos dados..."
                 If Not FOrdemServico("DataEmissao") Then GoTo GoSToSave
                 If Not FOrdemServico("Equipamento") Then GoTo GoSToSave
                 If Not FOrdemServico("Patrimonio") Then GoTo GoSToSave
                 
                 SCalculoOrdemServico

                 DataExpirar = DateAdd("d", 5, DataDemo)

                 If Format(DataExpirar, "yyyy/mm/dd") < Format(actDataEmissao.Text, "yyyy/mm/dd") Then
                          MsgBox "Erro ao abrir arquivo de Ordem de Serviço. Chame o suporte tecnico.", vbExclamation + vbOKOnly, "Consistencia de Dados"
                          Exit Sub
                 End If

        S_Message "Gravando"
                  With rstOrdemServico
                       If Trim(txtIDOrdemServico.Text) = vbNullString Then
                          .AddNew
                          InclusaoOrcamento = True
                       Else
                          .Find "ID_OrdemServico = " & txtIDOrdemServico.Text
                          If Not .EOF And Not Arg Then
                                    If MsgBox("Ordem de Serviço já Cadastrada!" & vbCrLf & _
                                       "Deseja realmente alterar?", _
                                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                       "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                                    End If
                           End If
                           InclusaoOrcamento = False

                           CnnConexao.BeginTrans
                           If actDataEmissao.Text <> "" Then !DataEmissao = actDataEmissao.Text
                           If actDataPrevisao.Text <> "" Then !DataPrevisaoEntrega = IIf(IsNull(actDataPrevisao.Text), Null, actDataPrevisao.Text)
                           !ID_Empresa = EmpresaID
                           !ID_Mecanico = cboMecanico.id
                           !ID_Equipamento = txtIdEquipamento.Text
                           !ID_Patrimonio = CboPatrimonio.id
                           !CodigoEquipamento = IIf(Trim(txtEquipamento.Text) = vbNullString, Null, txtEquipamento.Text)
                           !Equipamento = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                           !DefeitoApresentado = IIf(Trim(txtDefeitoApresentado.Text) = vbNullString, Null, txtDefeitoApresentado.Text)
                           !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                           !TotalServico = CDbl(IIf(Trim(txtTotalServicos.Text) = vbNullString, "0", txtTotalServicos.Text))
                           !TotalPecas = CDbl(IIf(Trim(txtTotalPecas.Text) = vbNullString, "0", txtTotalPecas.Text))
                           !TotalOrdemServico = CDbl(IIf(Trim(txtTotalOS.Text) = vbNullString, "0", txtTotalOS.Text))
                           !status = IIf(Trim(txtStatus.Text) = vbNullString, Null, txtStatus.Text)
                           !Elaborado = pUsuarioLogado
                           !FlagOSPropria = True
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           .Update
                           If InclusaoOrcamento Then .Requery

                           Let IDManutencao = !ID_OrdemServico
                       'End If
                     End With
                     CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = 1 " & _
                                         " where ID_Patrimonio = " & CboPatrimonio.id

                     Rem *** SERVIÇOS DA MANUTENÇÃO **************************
                       CnnConexao.Execute "Delete * from Eventos_OrdemServicoServicos Where ID_OrdemServico = " & IDManutencao
                       Dim AxContrato As String
                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridServicos
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                              CnnConexao.Execute "Insert into Eventos_OrdemServicoServicos  (ID_OrdemServico, ID_Servico, Quantidade, ValorUnitario, ValorTotal, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & IDManutencao & ", " & .TextMatrix(CountDetalhes, 0) & ", " & .TextMatrix(CountDetalhes, 3) & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 4), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & ",'" & Date & "')"
                                         End If
                                       Next
                                 End With

                        Rem *** PEÇAS DA MANUTENÇÃO**************************
                        CnnConexao.Execute "Delete * from Eventos_OrdemServicoPecas Where ID_OrdemServico = " & IDManutencao
                          
                        S_Message "Gravando os detalhes do Pedido"
                                  Dim ValorReposicao As Double
                                  With MSHFlexGridPecas
                                         For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                              CnnConexao.Execute "Insert into Eventos_OrdemServicoPecas (ID_OrdemServico, ID_Peca, EstoqueAtual, Quantidade, ValorUnitario, ValorTotal, DataCadastro) " & _
                                                     "Values " & _
                                                     "(" & IDManutencao & ", " & .TextMatrix(CountDetalhes, 0) & ", " & .TextMatrix(CountDetalhes, 3) & ", " & .TextMatrix(CountDetalhes, 4) & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 5), ".", ""), ",", ".") & ", " & Replace(Replace(.TextMatrix(CountDetalhes, 6), ".", ""), ",", ".") & ",'" & Date & "')"
                                              FAtualizaEstoque .TextMatrix(CountDetalhes, 0)
                                         End If
                                        
                                       Next
                                  End With

                         CnnConexao.CommitTrans
                         MsgBox "Ordem de Serviço Propria Atualizada com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                         rstOrdemServico.Close
                         Set rstOrdemServico = Nothing

                         Set rstOrdemServico = CreateObject("ADODB.RecordSet")
                         Set rstOrdemServico.ActiveConnection = CnnConexao
                             rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
                             
                         SSTabOrdemServico.Tab = 0
                         vrtAutomatico.Text = IDManutencao
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
         CnnConexao.RollbackTrans
         MsgBox "Houve um erro ao gravar a Ordem de Serviço. Verifique os dados informados!", vbExclamation + vbOKOnly, "Consistência de Dados"
         Set rstOrdemServico = CreateObject("ADODB.RecordSet")
         Set rstOrdemServico.ActiveConnection = CnnConexao
             rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
         S_EndOFMessage
End Sub

Private Sub SToLastRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstOrdemServico, MOVE_FIRST, Me) Then SToLoad
End Sub


Private Sub SToLoad()
                    
            On Error GoTo errGoSToLoad

            SToNew
        
            With rstOrdemServico
                    txtIDOrdemServico.Text = F_Zero(!ID_OrdemServico, 5)
                    If Not IsNull(!DataEmissao) Then actDataEmissao.Text = !DataEmissao
                    If Not IsNull(!DataPrevisaoEntrega) Then actDataPrevisao.Text = !DataPrevisaoEntrega
                    If Not IsNull(!ID_Mecanico) Then cboMecanico.id = !ID_Mecanico
                    If Not IsNull(!ID_Patrimonio) Then CboPatrimonio.id = !ID_Patrimonio
                    If Not IsNull(!ID_Equipamento) Then txtIdEquipamento.Text = !ID_Equipamento
                    If Not IsNull(!CodigoEquipamento) Then txtEquipamento.Text = !CodigoEquipamento
                    If Not IsNull(!Equipamento) Then txtDescricao.Text = !Equipamento
                    If Not IsNull(!ID_Patrimonio) Then CboPatrimonio.id = !ID_Patrimonio
                    If Not IsNull(!DefeitoApresentado) Then txtDefeitoApresentado.Text = !DefeitoApresentado
                    If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                    If Not IsNull(!TotalServico) Then txtTotalServicos.Text = Format(!TotalServico, cMaskCurrency)
                    If Not IsNull(!TotalPecas) Then txtTotalPecas.Text = Format(!TotalPecas, cMaskCurrency)
                    If Not IsNull(!TotalOrdemServico) Then txtTotalOS.Text = Format(!TotalOrdemServico, cMaskCurrency)
                    If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                    If Not IsNull(!status) Then txtStatus.Text = !status
                    If !FlagEncerrada Then txtStatus.Text = "ENCERRADA"
                    SCarregaPatrimonioOS !ID_Patrimonio
                    If Not IsNull(!ID_Patrimonio) Then CboPatrimonio.id = !ID_Patrimonio
                    mcroundbuttonMenu(14).Enabled = Not !FlagEncerrada
                    mcroundbuttonMenu(7).Enabled = Not !FlagEncerrada
            End With
            
            txtEquipamento.Enabled = False
            txtDescricao.Enabled = False
            CboPatrimonio.Enabled = False
            cmdConsultaEquipamento.Enabled = False
            
            SCarregaServicos txtIDOrdemServico.Text
            SCarregaPecas txtIDOrdemServico.Text
            SCalculoOrdemServico
            
            actDataEmissao.SetFocus
        
errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SCarregaServicos(argID As Long)
        Dim rstLoadServicos As New ADODB.Recordset
        Dim cmdLoadServicos As New ADODB.Command
         
         STituloGradeServico
         
         Set cmdLoadServicos.ActiveConnection = CnnConexao
             cmdLoadServicos.CommandText = "SP_ReturnOrdemServicoServicos"
         Set rstLoadServicos = cmdLoadServicos.Execute(, argID, adCmdStoredProc)
         With rstLoadServicos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Servico > 0 Then
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 0) = !ID_Servico
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 3) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 5) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridServicos.TextMatrix(MSHFlexGridServicos.Rows - 1, 6) = !ID_OrdemServicoServicos
                            S_FlexGridColor MSHFlexGridServicos
                            MSHFlexGridServicos.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadServicos = Nothing
                Set cmdLoadServicos = Nothing
         End With
         
End Sub

Private Sub SCarregaPecas(argID As Long)
        Dim rstLoadPecas As New ADODB.Recordset
        Dim cmdLoadPecas As New ADODB.Command
         
         STituloGradePeca
         
         Set cmdLoadPecas.ActiveConnection = CnnConexao
             cmdLoadPecas.CommandText = "SP_ReturnOrdemServicoPecas"
         Set rstLoadPecas = cmdLoadPecas.Execute(, argID, adCmdStoredProc)
         With rstLoadPecas
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Peca > 0 Then
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 0) = !ID_Peca
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 3) = IIf(IsNull(!EstoqueAtual), vbNullString, !EstoqueAtual)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 5) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridPecas.TextMatrix(MSHFlexGridPecas.Rows - 1, 7) = !ID_OrdemServicoPecas
                            S_FlexGridColor MSHFlexGridPecas
                            MSHFlexGridPecas.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadPecas = Nothing
                Set cmdLoadPecas = Nothing
         End With
         
End Sub
Private Sub SToExit()
        Unload Me
End Sub

Private Sub actDataEmissao_GotFocus()
        With actDataEmissao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataPrevisao.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub

Private Sub actDataPrevisao_GotFocus()
        With actDataPrevisao
             '.SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataPrevisao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboMecanico.SetFocus
End Sub

Private Sub actDataPrevisao_LostFocus()
        actDataPrevisao.BackColor = IniColorLostFocus
End Sub

Private Sub cboMecanico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEquipamento.SetFocus
End Sub

Private Sub CboPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDefeitoApresentado.SetFocus
End Sub

Private Sub cmdConsultaEquipamento_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Equipamento"
                .Show
        End With
End Sub

Private Sub cmdPecas_Click()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Pecas"
            .Show
       End With
End Sub

Private Sub cmdServico_Click()
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Servicos"
            .Show
       End With
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_CenterFormsSon HBSLoc, Me, 800
        Show
        Me.Top = 60
        S_BackColor Me
        Let sqlOrdemServico = "Select * From Eventos_OrdemServico " & _
                              "Where FlagOSPropria = true and FlagExclusao=False  " & _
                              "order by ID_OrdemServico"

        Set rstOrdemServico = CreateObject("ADODB.RecordSet")
        Set rstOrdemServico.ActiveConnection = CnnConexao
            rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
            
        SCombos
        SSTabOrdemServico.Tab = 0
        STituloGradePeca
        STituloGradeServico
        txtStatus.Text = "EM ANDAMENTO"
        actDataEmissao.Text = Date
        actDataEmissao.SetFocus
        
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
        Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstOrdemServico.Close
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
        End Select
End Sub

Private Sub STituloGradePeca()
            With MSHFlexGridPecas
                       .Clear: .Rows = 2: .Cols = 8: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 6700: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Estoque": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter
                       .Col = 4: .Text = "Qtde": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Valor Unitario": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Valor Total": .ColWidth(6) = 1750: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .ColWidth(7) = 0
                       .Row = 1: .Col = 2
            End With
End Sub
Private Sub STituloGradeServico()
           With MSHFlexGridServicos
                       .Clear: .Rows = 2: .Cols = 7: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Codigo": .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Serviço": .ColWidth(2) = 8500: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Qtde": .ColWidth(3) = 1500: .ColAlignment(3) = flexAlignRightCenter
                       .Col = 4: .Text = "Valor Unitario": .ColWidth(4) = 1500: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Valor Total": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .ColWidth(6) = 0
                       .Row = 1: .Col = 2
            End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
          Select Case Index
                   Case 14: SEncerrarOS
                   Case 13: StoExcluiPeca
                   Case 12: StoInsertPeca
                   Case 11: StoExcluiServico
                   Case 10: StoInsertServico
                   Case 9: SToExit
                   Case 8: SToNew
                   Case 7: SToSave True
                   Case 6: SToExclude
                   Case 5: SToSearch
                   Case 4: SToReport
                   Case 3: SToLastRegister
                   Case 2: SToNextRegister
                   Case 1: SToPreviousRegister
                   Case 0: SToFirstRegister
         End Select
End Sub
Private Sub StoExcluiServico()
              
            If txtLinhaGridServico.Text = vbNullString Then
                  S_ErroBox "Não há serviço para Excluir.", _
                            "Para excluir o serviço clique 2 vezes na grade para carregar o dados do Serviço.", _
                            "Validação de Dados"
                   Exit Sub
            
            End If

             If MsgBox(vbCrLf & "Deseja Realmente exluir este Serviço?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridPeca

             S_Message "Excluindo da grade..."
             CnnConexao.Execute "Delete from Eventos_OrdemServicoServicos " & _
                                "Where ID_Servico = " & IDServico & _
                                " and ID_OrdemServico = " & txtIDOrdemServico.Text
            SToNewServico
            SCarregaServicos txtIDOrdemServico.Text
            SCalculoOrdemServico
GoMSHFlexGridPeca:
            S_EndOFMessage
End Sub
Private Sub StoExcluiPeca()
              
            If txtLinhaGridPeca.Text = vbNullString Then
                  S_ErroBox "Não há Peça para Excluir.", _
                            "Para excluir a Peça clique 2 vezes na grade para carregar o dados.", _
                            "Validação de Dados"
                   Exit Sub
            
            End If

             If MsgBox(vbCrLf & "Deseja Realmente exluir esta Peça?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridPeca

             S_Message "Excluindo da grade..."
             CnnConexao.Execute "Delete from Eventos_OrdemServicoPecas " & _
                                "Where ID_Peca = " & IDPeca & _
                                " and ID_OrdemServico = " & txtIDOrdemServico.Text
            FAtualizaEstoque (IDPeca)
            SToNewPeca
            SCarregaPecas txtIDOrdemServico.Text
            SCalculoOrdemServico
GoMSHFlexGridPeca:
            S_EndOFMessage
End Sub
Private Sub SEncerrarOS()

        If Trim(txtIDOrdemServico.Text) = vbNullString Then
            S_ErroBox "Sem Ordem de Serviço ativa...", _
                     "Para poder excluir é necessário que a Ordem de Serviço esteja ativa em tela.", _
                     "Exclusão cancelada..."
            S_EndOFMessage
            Exit Sub
        End If
        If MsgBox("Deseja realmente Encerrar essa Ordem de Serviço?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Encerrando O.S de Terceiros..."
        CnnConexao.Execute "Update Eventos_OrdemServico set FlagEncerrada = 1 " & _
                           ", Status = 'ENCERRADA'" & _
                           ", LoginExclusao = '" & NomeUsuario & "'" & _
                           ", DataExclusao = '" & Date & "'" & _
                           "  Where ID_OrdemServico = " & txtIDOrdemServico.Text
        txtStatus.Text = "ENCERRADA"
        With rstOrdemServico
             !FlagEncerrada = 1
             !status = "ENCERRADA"
             !LoginExclusao = NomeUsuario
             !DataExclusao = Date
        End With
        'Libera o Patrimonio da Manutenção
        CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set FlagManutencao = 0 Where Patrimonio = '" & CboPatrimonio.Text & "'"
        
        mcroundbuttonMenu(14).Enabled = False
        MsgBox "Ordem de Serviço Interna Encerrada com Sucesso.", vbExclamation + vbOKOnly, "Consistencia de Dados"
        S_EndOFMessage
End Sub
Private Sub SToExclude()
        
        On Error GoTo errGoSToExclude
        If Trim(txtIDOrdemServico.Text) = vbNullString Then
           S_ErroBox "Sem Ordem de Serviço ativa...", _
                    "Para poder excluir é necessário que a Ordem de Serviço esteja ativa em tela.", _
                    "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir essa Ordem de Serviço?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
        CnnConexao.Execute "Delete * from Eventos_OrdemServico Where ID_OrdemServico = " & txtIDOrdemServico.Text
        CnnConexao.Execute "Delete * from Eventos_OrdemServicoServicos Where ID_OrdemServico = " & txtIDOrdemServico.Text
        Dim rstLoadPecas As New ADODB.Recordset
        Dim cmdLoadPecas As New ADODB.Command
        Set cmdLoadPecas.ActiveConnection = CnnConexao
            cmdLoadPecas.CommandText = "SP_ReturnOrdemServicoPecas"
        Set rstLoadPecas = cmdLoadPecas.Execute(, txtIDOrdemServico.Text, adCmdStoredProc)
        With rstLoadPecas
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                       If !ID_Peca > 0 Then
                          CnnConexao.Execute "Update Cadastro_Peças " & _
                                              " Set EstoqueSaida = EstoqueSaida - " & !quantidade & _
                                              " Where Cadastro_Peças.ID_Peça =" & !ID_Peca
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadPecas = Nothing
                Set cmdLoadPecas = Nothing
         End With
         CnnConexao.Execute "Delete * from Eventos_OrdemServicoPecas Where ID_OrdemServico = " & txtIDOrdemServico.Text
         Set rstOrdemServico = CreateObject("ADODB.RecordSet")
         Set rstOrdemServico.ActiveConnection = CnnConexao
            rstOrdemServico.Open sqlOrdemServico, , adOpenKeyset, adCmdTable
            
         SToNew
         
errGoSToExclude:
        S_EndOFMessage
End Sub
       
Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        CboPatrimonio.Clear
        txtEquipamento.Enabled = True
        txtDescricao.Enabled = True
        CboPatrimonio.Enabled = True
        cmdConsultaEquipamento.Enabled = True
        actDataPrevisao.Text = vbNullString
        txtStatus.Text = "EM ANDAMENTO"
        IDServico = 0
        IDPeca = 0
        txtTotalServicos.Text = 0
        txtTotalPecas.Text = 0
        txtTotalOS.Text = 0
        STituloGradePeca
        STituloGradeServico
        actDataEmissao.Text = Date
        actDataEmissao.SetFocus
        
errGoSToNew:
        S_EndOFMessage
End Sub
Private Sub SToNewServico()
         txtCodigoServico.Text = vbNullString
         txtServico.Text = vbNullString
         txtQuantidadeServico.Text = vbNullString
         txtValorUnitarioServico.Text = vbNullString
         txtValorTotalServico.Text = vbNullString
         txtCodigoServico.SetFocus
End Sub
Private Sub SToNewPeca()
         txtCodigoPeca.Text = vbNullString
         txtPeca.Text = vbNullString
         txtEstoqueAtual.Text = 0
         txtQuantidadePeca.Text = vbNullString
         txtValorUnitarioPeca.Text = vbNullString
         txtValorTotalPeca.Text = vbNullString
         txtCodigoPeca.SetFocus
End Sub
Private Sub SToReport()
On Error Resume Next
       If txtIDOrdemServico.Text = vbNullString Then Exit Sub
       
       'Insere Servicos e Peças no arquivo temporario
       StoCarregaServicosPecas
         
       Sleep 3000
        
       If rstOrdemServico.RecordCount > 0 Then rstOrdemServico.MoveFirst
       rstOrdemServico.Find "ID_OrdemServico = " & txtIDOrdemServico.Text
       If Not rstOrdemServico.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptOrdemServicoInterna.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Eventos_OrdemServico.FlagExclusao}=False " & _
                                                                " and {Eventos_OrdemServico.ID_OrdemServico} = " & txtIDOrdemServico.Text
                        ToolsIimpression.CRViewerRelatorios.Refresh
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing
      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage

End Sub

Private Sub MSHFlexGridPecas_Click()
        With MSHFlexGridPecas
            IDPeca = .TextMatrix(.Row, 0)
            txtCodigoPeca.Text = .TextMatrix(.Row, 1)
            txtPeca.Text = .TextMatrix(.Row, 2)
            txtEstoqueAtual.Text = .TextMatrix(.Row, 3)
            txtQuantidadePeca.Text = Format(.TextMatrix(.Row, 4), cMaskCurrency)
            txtValorUnitarioPeca.Text = Format(.TextMatrix(.Row, 5), cMaskCurrency)
            txtValorTotalPeca.Text = .TextMatrix(.Row, 6)
            txtLinhaGridPeca.Text = .Row
        End With
        txtCodigoPeca.SetFocus
End Sub

Private Sub MSHFlexGridServicos_DblClick()
         With MSHFlexGridServicos
            IDServico = .TextMatrix(.Row, 0)
            txtCodigoServico.Text = .TextMatrix(.Row, 1)
            txtServico.Text = .TextMatrix(.Row, 2)
            txtQuantidadeServico.Text = .TextMatrix(.Row, 3)
            txtValorUnitarioServico.Text = Format(.TextMatrix(.Row, 4), cMaskCurrency)
            txtValorTotalServico.Text = Format(.TextMatrix(.Row, 5), cMaskCurrency)
            txtLinhaGridServico.Text = .Row
        End With
        txtCodigoServico.SetFocus
End Sub


Private Sub txtEquipamento_GotFocus()
        With txtEquipamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                    Let SqlView = "Select * from Vendas_CadastroProdutos where Codigo = '" & txtEquipamento.Text & "' and FlagExclusao = False"
                    Set rstEquipamentos = CreateObject("ADODB.Recordset")
                    Set rstEquipamentos.ActiveConnection = CnnConexao
                        rstEquipamentos.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstEquipamentos
                        If .RecordCount > 0 Then
                           txtIdEquipamento.Text = !ID_Produto
                           txtEquipamento.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                           txtDescricao.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                        Else
                           S_ErroBox "Equipamento não foi localizado", _
                                     "Verifique se houve o cadastro deste Codigo.", _
                                     "Validação de Campo..."
                           txtEquipamento.SetFocus
                           Exit Sub
                        End If
                        SCarregaPatrimonios False
                        CboPatrimonio.SetFocus
                        Set rstEquipamentos = Nothing
                End With
        End If
End Sub

Private Sub txtEquipamento_LostFocus()
        txtEquipamento.BackColor = IniColorLostFocus
        
End Sub

Private Sub txtCodigoPeca_GotFocus()
        With txtCodigoPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
                    Let SqlView = "Select * from Cadastro_Peças where Codigo = '" & txtCodigoPeca.Text & "' and FlagExclusao = False"
                    Set rstPecas = CreateObject("ADODB.Recordset")
                    Set rstPecas.ActiveConnection = CnnConexao
                        rstPecas.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstPecas
                        If .RecordCount > 0 Then
                           IDPeca = !ID_Peça
                           txtCodigoPeca.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                           txtPeca = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                           txtEstoqueAtual.Text = IIf(IsNull(!EstoqueInicial), 0, !EstoqueInicial) + IIf(IsNull(!EstoqueEntrada), 0, !EstoqueEntrada) - IIf(IsNull(!EstoqueSaida), 0, !EstoqueSaida)
                           If txtQuantidadePeca.Text = "" Then txtQuantidadePeca.Text = 1
                           txtValorUnitarioPeca.Text = IIf(IsNull(!PrecoVenda), 0, Format(!PrecoVenda, cMaskCurrency))
                        Else
                           S_ErroBox "Codigo da Peça não foi localizado", _
                                     "Verifique se houve o cadastro deste Codigo.", _
                                     "Validação de Campo..."
                           txtCodigoPeca.SetFocus
                           Exit Sub
                        End If
                        txtQuantidadePeca.SetFocus
                        Set rstPecas = Nothing
                End With
        End If
        
End Sub

Private Sub txtCodigoPeca_LostFocus()
        txtCodigoPeca.BackColor = IniColorLostFocus
End Sub

Private Sub txtCodigoServico_GotFocus()
        With txtCodigoServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                    txtCodigoServico.Text = F_Zero(txtCodigoServico.Text, 4)
                    Let SqlView = "Select * from Cadastro_Servicos where Codigo = '" & txtCodigoServico.Text & "' and FlagExclusao = False"
                    Set rstServicos = CreateObject("ADODB.Recordset")
                    Set rstServicos.ActiveConnection = CnnConexao
                        rstServicos.Open SqlView, , adOpenForwardOnly, adLockReadOnly
                    With rstServicos
                        If .RecordCount > 0 Then
                           IDServico = !ID_Servico
                           txtServico = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                           If txtQuantidadeServico.Text = "" Then txtQuantidadeServico.Text = 1
                           txtValorUnitarioServico.Text = IIf(IsNull(!Valor), 0, Format(!Valor, cMaskCurrency))
                        Else
                           S_ErroBox "Serviço não foi localizado", _
                                     "Verifique se houve o cadastro deste Codigo.", _
                                     "Validação de Campo..."
                           txtCodigoServico.SetFocus
                           Exit Sub
                        End If
                        Set rstServicos = Nothing
                        Set cmdServicos = Nothing
                End With
                txtQuantidadeServico.SetFocus
        End If
        
End Sub

Private Sub txtCodigoServico_LostFocus()
        txtCodigoServico.BackColor = IniColorLostFocus
End Sub

Private Sub txtDefeitoApresentado_GotFocus()
        With txtDefeitoApresentado
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDefeitoApresentado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtDefeitoApresentado_LostFocus()
        txtDefeitoApresentado.BackColor = IniColorLostFocus
End Sub

Private Sub txtIdEquipamento_Change()
            Let SqlView = "Select * from Vendas_CadastroProdutos where Codigo = '" & txtEquipamento.Text & "' and FlagExclusao = False"
            Set rstEquipamentos = CreateObject("ADODB.Recordset")
            Set rstEquipamentos.ActiveConnection = CnnConexao
                rstEquipamentos.Open SqlView, , adOpenForwardOnly, adLockReadOnly
            With rstEquipamentos
                SCarregaPatrimonios True
                CboPatrimonio.SetFocus
                Set rstEquipamentos = Nothing
            End With
                    
End Sub

Private Sub txtIDOrdemServico_KeyPress(KeyAscii As Integer)
        If txtIDOrdemServico.Text = "" Then Exit Sub
        With rstOrdemServico
             If .RecordCount > 0 Then .MoveFirst
                .Find "ID_OrdemServico= " & txtIDOrdemServico.Text
                If Not .EOF Then SToLoad
        End With
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabOrdemServico.Tab = 1
           txtCodigoServico.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtQuantidadePeca_GotFocus()
        With txtQuantidadePeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadePeca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtQuantidadePeca.Text = "" Then txtQuantidadePeca.Text = 1
             txtValorUnitarioPeca.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtQuantidadePeca_LostFocus()
        txtQuantidadePeca.BackColor = IniColorLostFocus
End Sub

Private Sub txtQuantidadeServico_GotFocus()
        With txtQuantidadeServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadeServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtQuantidadeServico.Text = "" Then txtQuantidadeServico.Text = 1
             txtValorUnitarioServico.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtQuantidadeServico_LostFocus()
        txtQuantidadeServico.BackColor = IniColorLostFocus
End Sub



Private Sub txtValorTotalPeca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then StoInsertPeca
End Sub

Private Sub txtValorTotalServico_GotFocus()
         With txtValorTotalServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorTotalServico_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then StoInsertServico
End Sub

Private Sub txtValorTotalServico_LostFocus()
         txtValorTotalServico.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorUnitarioPeca_GotFocus()
        With txtValorUnitarioPeca
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitarioPeca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorUnitarioPeca.Text = "" Then txtValorUnitarioPeca.Text = 0
             txtValorUnitarioPeca.Text = Format(txtValorUnitarioPeca.Text, cMaskCurrency)
             txtValorTotalPeca.SetFocus
             'GRAVAR PEÇA NA GRADE
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitarioPeca_LostFocus()
        txtValorUnitarioPeca.BackColor = IniColorLostFocus
        txtValorTotalPeca.Text = Format(txtValorUnitarioPeca.Text * txtQuantidadePeca.Text, cMaskCurrency)
End Sub

Private Sub txtValorUnitarioServico_GotFocus()
        With txtValorUnitarioServico
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitarioServico_KeyPress(KeyAscii As Integer)

        If KeyAscii = vbKeyReturn Then
             If txtValorUnitarioServico.Text = "" Then txtValorUnitarioServico.Text = 0
             txtValorUnitarioServico.Text = Format(txtValorUnitarioServico.Text, cMaskCurrency)
             txtValorTotalServico.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitarioServico_LostFocus()
On Error Resume Next
        txtValorUnitarioServico.BackColor = IniColorLostFocus
        txtValorTotalServico.Text = Format(txtValorUnitarioServico.Text * txtQuantidadeServico.Text, cMaskCurrency)
End Sub

Private Sub vrtAutomatico_Change()
         If vrtAutomatico.Text = "" Then Exit Sub
        With rstOrdemServico
             If .RecordCount > 0 Then .MoveFirst
                .Find "ID_OrdemServico = " & vrtAutomatico.Text
                If Not .EOF Then SToLoad
        End With
End Sub

Private Sub StoCarregaServicosPecas()

 On Error GoTo ErrorCarregaServicosPecas

        'carregar os Servicos e acessorios num só arquivo
         CnnConexao.Execute "Delete * from Temp_Relatorio"
        
         Rem *** CARREGANDO SERVIÇOS  ***
         Dim rstTempServicos As New ADODB.Recordset
         Dim cmdTempServicos As New ADODB.Command
         
         Set cmdTempServicos.ActiveConnection = CnnConexao
             cmdTempServicos.CommandText = "SP_ReturnOrdemServicoServicos"
         Set rstTempServicos = cmdTempServicos.Execute(, txtIDOrdemServico.Text, adCmdStoredProc)
         With rstTempServicos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                             If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao,  Quantidade, Unitario, Total) " & _
                                                "Values " & _
                                                "(" & EmpresaID & ", " & txtIDOrdemServico.Text & ", '" & !Codigo & "', '" & !Descricao & "',  " & !quantidade & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                             End If
                            .MoveNext
                   Loop
                End If
                .Requery
                .Close
                Set rstTempServicos = Nothing
                Set rstTempServicos = Nothing
         End With
         

         Rem *** CARREGANDO Peças ***
         Dim rstTempPecas As New ADODB.Recordset
         Dim cmdTempPecas As New ADODB.Command
         
         Set cmdTempPecas.ActiveConnection = CnnConexao
             cmdTempPecas.CommandText = "SP_ReturnOrdemServicoPecas"
         Set rstTempPecas = cmdTempPecas.Execute(, txtIDOrdemServico.Text, adCmdStoredProc)
         With rstTempPecas
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Do While Not .EOF
                         If !Codigo <> vbNullString Then
                                CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Quantidade, Unitario, Total) " & _
                                                       "Values " & _
                                                       "(" & EmpresaID & ", " & txtIDOrdemServico.Text & ", '" & !Codigo & "', '" & !Descricao & "', " & Replace(!quantidade, ",", ".") & "," & Replace(Replace(!ValorUnitario, ".", ""), ",", ".") & ", " & Replace(Replace(!ValorTotal, ".", ""), ",", ".") & ")"
                         End If
                         .MoveNext
                 Loop
              End If
              .Requery
              .Close
              Set rstTempPecas = Nothing
              Set cmdTempPecas = Nothing
         End With
  

ErrorCarregaServicosPecas:
        S_EndOFMessage

End Sub


