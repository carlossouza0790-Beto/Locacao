VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form ToolsConfigurations 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configurações do Sistema..."
   ClientHeight    =   6795
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10170
   Icon            =   "Tools_Configurations.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6795
   ScaleWidth      =   10170
   Begin TabDlg.SSTab SSTabConfig 
      Height          =   5535
      Left            =   0
      TabIndex        =   52
      Top             =   840
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   9763
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   10
      Tab             =   7
      TabsPerRow      =   6
      TabHeight       =   706
      ForeColor       =   8421376
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Ambiente"
      TabPicture(0)   =   "Tools_Configurations.frx":030A
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameConfiguracoes(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Propriedade"
      TabPicture(1)   =   "Tools_Configurations.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameConfiguracoes(9)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Validação"
      TabPicture(2)   =   "Tools_Configurations.frx":0342
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameConfiguracoes(1)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Relatório"
      TabPicture(3)   =   "Tools_Configurations.frx":035E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "SSTabReport"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Caminhos"
      TabPicture(4)   =   "Tools_Configurations.frx":037A
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "FrameConfiguracoes(11)"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "Cores"
      TabPicture(5)   =   "Tools_Configurations.frx":0396
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "FrameConfiguracoes(15)"
      Tab(5).Control(0).Enabled=   0   'False
      Tab(5).ControlCount=   1
      TabCaption(6)   =   "e_mails"
      TabPicture(6)   =   "Tools_Configurations.frx":03B2
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "FrameConfiguracoes(2)"
      Tab(6).Control(0).Enabled=   0   'False
      Tab(6).ControlCount=   1
      TabCaption(7)   =   "Estoque"
      TabPicture(7)   =   "Tools_Configurations.frx":03CE
      Tab(7).ControlEnabled=   -1  'True
      Tab(7).Control(0)=   "FrameConfiguracoes(12)"
      Tab(7).Control(0).Enabled=   0   'False
      Tab(7).ControlCount=   1
      TabCaption(8)   =   "Forma de Pagamento"
      TabPicture(8)   =   "Tools_Configurations.frx":03EA
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "FrameConfiguracoes(13)"
      Tab(8).Control(0).Enabled=   0   'False
      Tab(8).ControlCount=   1
      TabCaption(9)   =   "Notas Fiscais"
      TabPicture(9)   =   "Tools_Configurations.frx":0406
      Tab(9).ControlEnabled=   0   'False
      Tab(9).Control(0)=   "FrameConfiguracoes(14)"
      Tab(9).Control(0).Enabled=   0   'False
      Tab(9).ControlCount=   1
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Definições da Nota Fiscais"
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
         Height          =   4500
         Index           =   14
         Left            =   -74880
         TabIndex        =   156
         Top             =   120
         Width           =   9690
         Begin VB.TextBox txtLastNumberNF 
            Alignment       =   1  'Right Justify
            Height          =   315
            IMEMode         =   3  'DISABLE
            Left            =   7800
            MaxLength       =   10
            TabIndex        =   158
            Top             =   480
            Width           =   1305
         End
         Begin VB.Image Image2 
            Height          =   480
            Left            =   120
            Picture         =   "Tools_Configurations.frx":0422
            Top             =   240
            Width           =   480
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Informe o último número impresso:"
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
            Left            =   4680
            TabIndex        =   157
            ToolTipText     =   "Descrição por extenso da FormaPagamento..."
            Top             =   480
            Width           =   3045
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Forma de Pagamento"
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
         Height          =   4500
         Index           =   13
         Left            =   -74880
         TabIndex        =   150
         Top             =   165
         Width           =   9690
         Begin VB.TextBox txtIDFormaPagamento 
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
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   40
            TabIndex        =   151
            Top             =   1680
            Visible         =   0   'False
            Width           =   1095
         End
         Begin MSComctlLib.ListView ListViewFormaPagamento 
            Height          =   2895
            Left            =   1560
            TabIndex        =   152
            ToolTipText     =   "Grade de visualização de Registros..."
            Top             =   1320
            Width           =   6375
            _ExtentX        =   11245
            _ExtentY        =   5106
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            Checkboxes      =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   0
            BackColor       =   14737632
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin VB.Label labTitulo 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Informe a forma de pagamento que não deve ser excluida pelo usuário.  Sim=Permissão para Excluir / Não=Não poderá excluir."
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
            Height          =   840
            Index           =   0
            Left            =   1560
            TabIndex        =   153
            ToolTipText     =   "Descrição por extenso da FormaPagamento..."
            Top             =   480
            Width           =   6495
         End
         Begin VB.Image Image1 
            Height          =   480
            Left            =   120
            Picture         =   "Tools_Configurations.frx":072C
            Top             =   240
            Width           =   480
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Estoque"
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
         Height          =   4500
         Index           =   12
         Left            =   120
         TabIndex        =   147
         Top             =   165
         Width           =   9690
         Begin VB.CheckBox cheEstoque 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Ativar controle do Estoque"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Index           =   0
            Left            =   120
            TabIndex        =   148
            ToolTipText     =   "Permite controlar as entradas e saídas para o Estoque.  Atualiza o Estoque Disponivel, Estoque Atual e Estoque Reservado."
            Top             =   360
            Width           =   4695
         End
         Begin VB.Label LabelEstoque 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   0
            Left            =   120
            TabIndex        =   149
            Top             =   3840
            Width           =   9495
         End
         Begin VB.Line LineConfig 
            Index           =   7
            X1              =   0
            X2              =   9720
            Y1              =   3720
            Y2              =   3720
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Propriedades"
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
         Height          =   4500
         Index           =   9
         Left            =   -74880
         TabIndex        =   95
         Top             =   120
         Width           =   9690
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Sistema"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1695
            Index           =   6
            Left            =   600
            TabIndex        =   100
            Top             =   360
            Width           =   4095
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Exibir barra de progresso..."
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   15
               ToolTipText     =   "Permite exibir a barra de processo para visualizar melhor o processo..."
               Top             =   1080
               Width           =   3855
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Start na ultima janela aberta..."
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   16
               ToolTipText     =   "Permite que assim que abrir o sistema seja carregada a uma janela de trabalho, utilizada pelo usuário..."
               Top             =   1320
               Width           =   3855
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Ativar processo do arquivo Espião;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   14
               ToolTipText     =   "Permite acompanhar todo o andamento do usuário dentro do sistema e saber o que o mesmo anda fazendo..."
               Top             =   840
               Width           =   3855
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Avisar pouco Espaço no HD:"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   13
               ToolTipText     =   "Permite que o sistema avise assim que o espaço no Hard Disk não é suficiente para trabalhar com o sistema..."
               Top             =   600
               Width           =   3255
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Backup na saida do sistema;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Index           =   0
               Left            =   120
               TabIndex        =   12
               ToolTipText     =   "Permite que o sistema ao sair, peça para efetuar o backup... "
               Top             =   360
               Width           =   3255
            End
         End
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Padronização"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1575
            Index           =   5
            Left            =   4800
            TabIndex        =   99
            Top             =   2040
            Width           =   4095
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Ativar auto-pesquisa de CEP;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   23
               ToolTipText     =   "Busca o CEP informado na tabela de CEP..."
               Top             =   840
               Width           =   3570
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Retirar caracteres acentuados;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   22
               ToolTipText     =   "Permite que o sistema retire todos os caracteres acentuados..."
               Top             =   600
               Width           =   3330
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Ativar letras MAIUSCULAS;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   21
               ToolTipText     =   "Permite que o sistema transforme todas os caracterem em letra maiuscula..."
               Top             =   360
               Width           =   3255
            End
         End
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Posicionamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1575
            Index           =   4
            Left            =   600
            TabIndex        =   98
            Top             =   2040
            Width           =   4095
            Begin VB.Frame FrameConfiguracoes 
               BorderStyle     =   0  'None
               Height          =   855
               Index           =   7
               Left            =   1680
               TabIndex        =   102
               Top             =   600
               Width           =   2295
               Begin VB.OptionButton optPositioning 
                  Caption         =   "Novo Registro"
                  Height          =   195
                  Index           =   2
                  Left            =   600
                  TabIndex        =   105
                  Top             =   600
                  Value           =   -1  'True
                  Width           =   1695
               End
               Begin VB.OptionButton optPositioning 
                  Caption         =   "último Registro"
                  Height          =   195
                  Index           =   1
                  Left            =   360
                  TabIndex        =   104
                  Top             =   360
                  Width           =   1695
               End
               Begin VB.OptionButton optPositioning 
                  Caption         =   "primeiro Registro"
                  Height          =   195
                  Index           =   0
                  Left            =   120
                  TabIndex        =   103
                  Top             =   120
                  Width           =   1695
               End
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Posicionamento de Registro;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   17
               ToolTipText     =   "Permite escolher em qual posicionamento deve iniciar a janela de trabalho..."
               Top             =   360
               Width           =   3375
            End
         End
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Gravação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1695
            Index           =   3
            Left            =   4800
            TabIndex        =   97
            Top             =   360
            Width           =   4095
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Auto Gravar no último Campo;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   19
               ToolTipText     =   "Permite ao chegar no último campo pedi para efetuar a gravação..."
               Top             =   600
               Width           =   3855
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Gravar Ocorrencia de Erro em Log;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   20
               ToolTipText     =   "Grava as ocorrencia de erros em arquivos padrão TXT para uma avaliação melhor da seu suporte..."
               Top             =   840
               Width           =   3510
            End
            Begin VB.CheckBox cheAction 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Gravar após qualquer mudança;"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Left            =   120
               TabIndex        =   18
               ToolTipText     =   "Ativa a gravação após qualquer mudança feita na qual o usuário resolveu sair..."
               Top             =   360
               Width           =   3675
            End
         End
         Begin VB.Label LabelAmbiente 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   1
            Left            =   120
            TabIndex        =   101
            Top             =   3840
            Width           =   9495
         End
         Begin VB.Line LineConfig 
            Index           =   1
            X1              =   0
            X2              =   9720
            Y1              =   3720
            Y2              =   3720
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Validação"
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
         Height          =   4500
         Index           =   1
         Left            =   -74880
         TabIndex        =   92
         Top             =   120
         Width           =   9735
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Checagens"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1770
            Index           =   3
            Left            =   1680
            TabIndex        =   94
            Top             =   240
            Width           =   3135
            Begin VB.CheckBox cheValidation 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Validar Inscrição Estadual"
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
               Left            =   120
               TabIndex        =   28
               ToolTipText     =   "Validar o cartão de credito..."
               Top             =   1440
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Validar CNPJ"
               BeginProperty DataFormat 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "True"
                  FalseValue      =   "False"
                  NullValue       =   ""
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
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
               Index           =   0
               Left            =   120
               TabIndex        =   24
               ToolTipText     =   "Valida os numeros que compõem o CNPJ..."
               Top             =   360
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Validar CPF"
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
               Left            =   120
               TabIndex        =   25
               ToolTipText     =   "Validar CPF"
               Top             =   630
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Validar e-mail"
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
               Left            =   120
               TabIndex        =   26
               ToolTipText     =   "Validar formação do e-mail..."
               Top             =   900
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Validar Cartão de Credito"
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
               Left            =   120
               TabIndex        =   27
               ToolTipText     =   "Validar o cartão de credito..."
               Top             =   1160
               Width           =   2955
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "Feriados/Finais de Semana..."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1530
            Left            =   1680
            TabIndex        =   93
            Top             =   2040
            Width           =   6375
            Begin VB.OptionButton optHoliday 
               Caption         =   "Configura Data para Depois do Feriado ou Final de Semana..."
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
               Left            =   120
               TabIndex        =   30
               ToolTipText     =   "Data colocada depois do feriado ou final de semana"
               Top             =   720
               Value           =   -1  'True
               Width           =   6015
            End
            Begin VB.OptionButton optHoliday 
               Caption         =   "Configura Data para Antes do Feriado ou Final de Semana..."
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
               Index           =   0
               Left            =   120
               TabIndex        =   29
               ToolTipText     =   "Data é colocada antes do feriado ou final de semana"
               Top             =   360
               Width           =   5895
            End
            Begin VB.OptionButton optHoliday 
               Caption         =   "Configura Data para Aceitar o Feriado ou Final de Semana"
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
               Left            =   120
               TabIndex        =   31
               ToolTipText     =   "Data aceita em pleno feriado ou final de semana"
               Top             =   1080
               Width           =   6015
            End
         End
         Begin VB.Label LabelAmbiente 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   2
            Left            =   120
            TabIndex        =   106
            Top             =   3840
            Width           =   9495
         End
         Begin VB.Line LineConfig 
            Index           =   2
            X1              =   0
            X2              =   9720
            Y1              =   3720
            Y2              =   3720
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Caminhos"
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
         Height          =   4500
         Index           =   11
         Left            =   -74880
         TabIndex        =   68
         Top             =   120
         Width           =   9735
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   6
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0A36
            Style           =   1  'Graphical
            TabIndex        =   126
            Top             =   4080
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   5
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0B20
            Style           =   1  'Graphical
            TabIndex        =   125
            Top             =   3480
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   4
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0C0A
            Style           =   1  'Graphical
            TabIndex        =   124
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   3
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0CF4
            Style           =   1  'Graphical
            TabIndex        =   123
            Top             =   2280
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   2
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0DDE
            Style           =   1  'Graphical
            TabIndex        =   122
            Top             =   1680
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   1
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0EC8
            Style           =   1  'Graphical
            TabIndex        =   121
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton ButtonFolder 
            Appearance      =   0  'Flat
            BackColor       =   &H0000FFFF&
            Height          =   300
            Index           =   0
            Left            =   9240
            MaskColor       =   &H0000FFFF&
            Picture         =   "Tools_Configurations.frx":0FB2
            Style           =   1  'Graphical
            TabIndex        =   120
            Top             =   480
            Width           =   375
         End
         Begin VB.Frame Frame1 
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
            ForeColor       =   &H00C00000&
            Height          =   4215
            Left            =   60
            TabIndex        =   116
            Top             =   240
            Width           =   2775
            Begin VB.DirListBox DirConfig 
               BackColor       =   &H00C0C0C0&
               Height          =   1665
               Left            =   120
               TabIndex        =   119
               Top             =   720
               Width           =   2535
            End
            Begin VB.DriveListBox DriveConfig 
               BackColor       =   &H00C0C0C0&
               Height          =   315
               Left            =   120
               TabIndex        =   118
               Top             =   360
               Width           =   2535
            End
            Begin VB.FileListBox FileConfig 
               BackColor       =   &H00C0C0C0&
               Height          =   1650
               Left            =   120
               TabIndex        =   117
               Top             =   2520
               Width           =   2535
            End
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   1
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":109C
            Style           =   1  'Graphical
            TabIndex        =   82
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   0
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":1186
            Style           =   1  'Graphical
            TabIndex        =   81
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   1
            Left            =   2880
            TabIndex        =   80
            Top             =   1080
            Width           =   5985
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   0
            Left            =   2880
            TabIndex        =   79
            Top             =   480
            Width           =   5985
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   2
            Left            =   2880
            TabIndex        =   78
            Top             =   1680
            Width           =   5985
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   2
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":1270
            Style           =   1  'Graphical
            TabIndex        =   77
            Top             =   1680
            Width           =   375
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   3
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":135A
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   2280
            Width           =   375
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   4
            Left            =   2880
            TabIndex        =   75
            Top             =   2880
            Width           =   5985
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   4
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":1444
            Style           =   1  'Graphical
            TabIndex        =   74
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   5
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":152E
            Style           =   1  'Graphical
            TabIndex        =   73
            Top             =   3480
            Width           =   375
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   5
            Left            =   2880
            TabIndex        =   72
            Top             =   3480
            Width           =   5985
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   3
            Left            =   2880
            TabIndex        =   71
            Top             =   2280
            Width           =   5985
         End
         Begin VB.TextBox txtPath 
            Height          =   315
            Index           =   6
            Left            =   2880
            TabIndex        =   70
            Top             =   4080
            Width           =   5985
         End
         Begin VB.CommandButton ButtonCommPath 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   6
            Left            =   8880
            MaskColor       =   &H0000C0C0&
            Picture         =   "Tools_Configurations.frx":1618
            Style           =   1  'Graphical
            TabIndex        =   69
            Top             =   4080
            Width           =   375
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Relatórios:"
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
            Left            =   2880
            TabIndex        =   89
            Top             =   840
            Width           =   975
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Base de dados:"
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
            Index           =   0
            Left            =   2880
            TabIndex        =   88
            Top             =   240
            Width           =   1440
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Sistema de Ajuda:"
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
            Left            =   2880
            TabIndex        =   87
            Top             =   1440
            Width           =   1635
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Área de Imagem:"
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
            Left            =   2880
            TabIndex        =   86
            Top             =   2640
            Width           =   1545
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Estruturas de Texto:"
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
            Left            =   2880
            TabIndex        =   85
            Top             =   3240
            Width           =   1770
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Área de Backup:"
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
            Left            =   2880
            TabIndex        =   84
            Top             =   2040
            Width           =   1500
         End
         Begin VB.Label labCaminho 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Logotipo Principal:"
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
            Left            =   2880
            TabIndex        =   83
            Top             =   3840
            Width           =   1665
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Cores"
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
         Height          =   4500
         Index           =   15
         Left            =   -74880
         TabIndex        =   67
         Top             =   120
         Width           =   9735
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Grade"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1455
            Index           =   10
            Left            =   720
            TabIndex        =   134
            Top             =   1560
            Width           =   8895
            Begin VB.CommandButton ButtonColor 
               Appearance      =   0  'Flat
               BackColor       =   &H0000FFFF&
               Height          =   300
               Index           =   4
               Left            =   5400
               MaskColor       =   &H0000FFFF&
               Picture         =   "Tools_Configurations.frx":1702
               Style           =   1  'Graphical
               TabIndex        =   143
               Top             =   1080
               Width           =   375
            End
            Begin VB.CommandButton ButtonColor 
               Appearance      =   0  'Flat
               BackColor       =   &H0000FFFF&
               Height          =   300
               Index           =   3
               Left            =   5400
               MaskColor       =   &H0000FFFF&
               Picture         =   "Tools_Configurations.frx":188C
               Style           =   1  'Graphical
               TabIndex        =   140
               Top             =   720
               Width           =   375
            End
            Begin VB.CommandButton ButtonColor 
               Appearance      =   0  'Flat
               BackColor       =   &H0000FFFF&
               Height          =   300
               Index           =   2
               Left            =   5400
               MaskColor       =   &H0000FFFF&
               Picture         =   "Tools_Configurations.frx":1A16
               Style           =   1  'Graphical
               TabIndex        =   137
               Top             =   360
               Width           =   375
            End
            Begin VB.Label LabelColor 
               BorderStyle     =   1  'Fixed Single
               Height          =   300
               Index           =   4
               Left            =   3720
               TabIndex        =   142
               Top             =   1080
               Width           =   1695
            End
            Begin VB.Label LabelTitulo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Segunda cor do Zebrado:"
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
               Left            =   1275
               TabIndex        =   141
               Top             =   1080
               Width           =   2310
            End
            Begin VB.Label LabelColor 
               BorderStyle     =   1  'Fixed Single
               Height          =   300
               Index           =   3
               Left            =   3720
               TabIndex        =   139
               Top             =   720
               Width           =   1695
            End
            Begin VB.Label LabelTitulo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Primeira cor do Zebrado:"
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
               Left            =   1350
               TabIndex        =   138
               Top             =   720
               Width           =   2235
            End
            Begin VB.Label LabelColor 
               BorderStyle     =   1  'Fixed Single
               Height          =   300
               Index           =   2
               Left            =   3720
               TabIndex        =   136
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label LabelTitulo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cor de marcação da linha da grade:"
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
               Left            =   360
               TabIndex        =   135
               Top             =   360
               Width           =   3225
            End
         End
         Begin VB.Frame FrameConfiguracoes 
            Caption         =   "Campos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   1215
            Index           =   8
            Left            =   720
            TabIndex        =   127
            Top             =   240
            Width           =   8895
            Begin VB.CommandButton ButtonColor 
               Appearance      =   0  'Flat
               BackColor       =   &H0000FFFF&
               Height          =   300
               Index           =   1
               Left            =   5400
               MaskColor       =   &H0000FFFF&
               Picture         =   "Tools_Configurations.frx":1BA0
               Style           =   1  'Graphical
               TabIndex        =   133
               Top             =   720
               Width           =   375
            End
            Begin VB.CommandButton ButtonColor 
               Appearance      =   0  'Flat
               BackColor       =   &H0000FFFF&
               Height          =   300
               Index           =   0
               Left            =   5400
               MaskColor       =   &H0000FFFF&
               Picture         =   "Tools_Configurations.frx":1D2A
               Style           =   1  'Graphical
               TabIndex        =   132
               Top             =   360
               Width           =   375
            End
            Begin VB.Label LabelTitulo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cor do campo quando recebe o Foco..."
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
               Index           =   0
               Left            =   120
               TabIndex        =   131
               Top             =   360
               Width           =   3510
            End
            Begin VB.Label LabelColor 
               BorderStyle     =   1  'Fixed Single
               Height          =   300
               Index           =   0
               Left            =   3720
               TabIndex        =   130
               Top             =   360
               Width           =   1695
            End
            Begin VB.Label LabelTitulo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cor do campo quando perder o  Foco..."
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
               Left            =   120
               TabIndex        =   129
               Top             =   720
               Width           =   3510
            End
            Begin VB.Label LabelColor 
               BorderStyle     =   1  'Fixed Single
               Height          =   300
               Index           =   1
               Left            =   3720
               TabIndex        =   128
               Top             =   720
               Width           =   1695
            End
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "e-mails"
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
         Height          =   4500
         Index           =   2
         Left            =   -74880
         TabIndex        =   56
         Top             =   120
         Width           =   9735
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Informe os paramêtros para abertura do e-mail"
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
            Height          =   1215
            Index           =   20
            Left            =   1800
            TabIndex        =   62
            Top             =   600
            Width           =   7695
            Begin VB.TextBox txtSaida 
               Height          =   315
               Left            =   3360
               MaxLength       =   50
               TabIndex        =   64
               Top             =   360
               Width           =   4185
            End
            Begin VB.TextBox txtPorta 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3360
               MaxLength       =   5
               TabIndex        =   63
               Text            =   "00"
               Top             =   720
               Width           =   1305
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Saída SMTP:"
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
               Left            =   2055
               TabIndex        =   66
               Top             =   360
               Width           =   1200
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Porta:"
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
               Left            =   2610
               TabIndex        =   65
               Top             =   720
               Width           =   525
            End
         End
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Informe os paramêtros para autenticar os e-mails"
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
            Height          =   1215
            Index           =   21
            Left            =   1800
            TabIndex        =   57
            Top             =   2520
            Width           =   7695
            Begin VB.TextBox TxtSenha 
               Height          =   315
               IMEMode         =   3  'DISABLE
               Left            =   3360
               MaxLength       =   20
               PasswordChar    =   "*"
               TabIndex        =   59
               Top             =   720
               Width           =   1305
            End
            Begin VB.TextBox TxtUsuario 
               Height          =   315
               Left            =   3360
               MaxLength       =   30
               TabIndex        =   58
               Top             =   360
               Width           =   4185
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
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
               Height          =   240
               Left            =   2505
               TabIndex        =   61
               Top             =   720
               Width           =   630
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Usuário:"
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
               Left            =   2505
               TabIndex        =   60
               Top             =   360
               Width           =   750
            End
         End
      End
      Begin VB.Frame FrameConfiguracoes 
         Caption         =   "Ambiente"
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
         Height          =   4500
         Index           =   0
         Left            =   -74880
         TabIndex        =   53
         Top             =   165
         Width           =   9690
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir ajuda de campo."
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   4920
            TabIndex        =   159
            ToolTipText     =   "Exibir o Fantasia (Apelido) dos cadastro que o contém."
            Top             =   360
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir o Nome Fantasia"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   155
            ToolTipText     =   "Exibir o Fantasia (Apelido) dos cadastro que o contém."
            Top             =   3480
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Extenso de data resumida"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   154
            ToolTipText     =   "Permite que seja exibido o extenso da data com apenas três posição (Ex.: Segunda-Feira = Seg)"
            Top             =   3240
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Automaticamente um  Novo Código"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   11
            ToolTipText     =   "Permite que o sistema informe o último código que será gerado para o futuro cadastro..."
            Top             =   3000
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Grade na entrada de dados"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   10
            ToolTipText     =   "Permite iniciar as janelas de trabalho com uma grade para facilitar a localização de informações."
            Top             =   2760
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Teclas de Atalhos;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   2
            ToolTipText     =   "Teclas de atalhos, são teclas especiais que permite acionar uma operação sem o auxilio do mouse..."
            Top             =   840
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Barra Atalhos dos Icone;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   1
            ToolTipText     =   "Permite exibir barra (lado esquerdo na vertical) que contém todos os icones de operação do sistema..."
            Top             =   600
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Tela de Apresentação;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Index           =   0
            Left            =   120
            TabIndex        =   0
            ToolTipText     =   "Permite que ao iniciar o sistema seja apresentado o logotipo da empresa e dados tecnicos do sistema..."
            Top             =   360
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Data Atual Automatica;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   3
            ToolTipText     =   "Permite que os campos datas (vazios) recebam datas atuais para evitar digitação..."
            Top             =   1080
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir a Lista do Combo;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   7
            ToolTipText     =   "Permite assim que o combo receber o foco, mostrar a sua lista de itens..."
            Top             =   2040
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Botão de e-mail;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   4
            ToolTipText     =   "Permite Exibir (ligar)  o botão de e-mail nas janela que permitem Enviar/Receber e-mail..."
            Top             =   1320
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir o NÂO como botão padrão;"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   5
            ToolTipText     =   "Exibi em todas as  perguntas/advertencias o botão ""NÂO"" como padrão..."
            Top             =   1560
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir janelas com efeito."
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   6
            ToolTipText     =   "Efeito de janela abrindo do centro para fora."
            Top             =   1800
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Combos com Código"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   8
            ToolTipText     =   "Permite que as combos recebam o código refente o assunto em descrição..."
            Top             =   2280
            Width           =   4695
         End
         Begin VB.CheckBox cheToShow 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Exibir Combos a 1ª informação"
            BeginProperty DataFormat 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "True"
               FalseValue      =   "False"
               NullValue       =   ""
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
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
            Left            =   120
            TabIndex        =   9
            ToolTipText     =   "Permite que os combos venham a primeira informação escolhida...."
            Top             =   2520
            Width           =   4695
         End
         Begin VB.Line LineConfig 
            Index           =   0
            X1              =   0
            X2              =   9720
            Y1              =   3720
            Y2              =   3720
         End
         Begin VB.Label LabelAmbiente 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Index           =   0
            Left            =   120
            TabIndex        =   96
            Top             =   3840
            Width           =   9495
         End
      End
      Begin TabDlg.SSTab SSTabReport 
         Height          =   4680
         Left            =   -74960
         TabIndex        =   90
         Top             =   40
         Width           =   9900
         _ExtentX        =   17463
         _ExtentY        =   8255
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   600
         ForeColor       =   16776960
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Propriedades"
         TabPicture(0)   =   "Tools_Configurations.frx":1EB4
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "fraConfiguracoes(5)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Efeitos"
         TabPicture(1)   =   "Tools_Configurations.frx":1ED0
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "fraConfiguracoes(7)"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Parametrização"
         TabPicture(2)   =   "Tools_Configurations.frx":1EEC
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "fraConfiguracoes(22)"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Preview"
         TabPicture(3)   =   "Tools_Configurations.frx":1F08
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "fraConfiguracoes(0)"
         Tab(3).ControlCount=   1
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Efeitos"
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
            Height          =   4095
            Index           =   7
            Left            =   -74880
            TabIndex        =   111
            ToolTipText     =   "Efeitos são definicoes que devem ser colocar tanto na tela como no papel."
            Top             =   480
            Width           =   9615
            Begin VB.CommandButton ButtonCommPath 
               Appearance      =   0  'Flat
               BackColor       =   &H0000C0C0&
               Height          =   300
               Index           =   7
               Left            =   9120
               MaskColor       =   &H0000C0C0&
               Picture         =   "Tools_Configurations.frx":1F24
               Style           =   1  'Graphical
               TabIndex        =   145
               Top             =   600
               Visible         =   0   'False
               Width           =   375
            End
            Begin VB.TextBox txtLocalDaLogomarca 
               Height          =   315
               Left            =   4560
               Locked          =   -1  'True
               TabIndex        =   144
               Top             =   600
               Visible         =   0   'False
               Width           =   4575
            End
            Begin VB.CheckBox cheReportEfeitos 
               Caption         =   "Exibir Janela Maximinizada"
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
               Left            =   120
               TabIndex        =   47
               Top             =   1080
               Width           =   4440
            End
            Begin VB.CheckBox cheReportEfeitos 
               Caption         =   "Exibir caminho da Estrutura"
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
               Left            =   120
               TabIndex        =   46
               Top             =   840
               Width           =   4440
            End
            Begin VB.CheckBox cheReportEfeitos 
               Caption         =   "Exibir Linhas Zebras"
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
               Index           =   0
               Left            =   120
               TabIndex        =   44
               Top             =   360
               Width           =   4440
            End
            Begin VB.CheckBox cheReportEfeitos 
               Caption         =   "Exibir Logotipo"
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
               Left            =   120
               TabIndex        =   45
               Top             =   600
               Width           =   4440
            End
            Begin VB.Image ImageReport 
               Height          =   2415
               Left            =   4560
               Stretch         =   -1  'True
               Top             =   960
               Width           =   4575
            End
            Begin VB.Label labCaminho 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Informe o caminho onde se encontra a Logomarca..."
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
               Left            =   4560
               TabIndex        =   146
               Top             =   360
               Width           =   4620
            End
            Begin VB.Label LabelAmbiente 
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Index           =   4
               Left            =   120
               TabIndex        =   113
               Top             =   3600
               Width           =   9495
            End
            Begin VB.Line LineConfig 
               Index           =   4
               X1              =   0
               X2              =   9720
               Y1              =   3480
               Y2              =   3480
            End
         End
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Parametrização"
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
            Height          =   4095
            Index           =   22
            Left            =   -74880
            TabIndex        =   108
            Top             =   480
            Width           =   9615
            Begin VB.TextBox txtReportParametrizacao 
               Height          =   315
               Index           =   1
               Left            =   120
               MaxLength       =   255
               TabIndex        =   49
               Top             =   1200
               Width           =   9375
            End
            Begin VB.TextBox txtReportParametrizacao 
               Height          =   315
               Index           =   0
               Left            =   120
               MaxLength       =   255
               TabIndex        =   48
               Top             =   600
               Width           =   9375
            End
            Begin VB.Label LabelAmbiente 
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Index           =   5
               Left            =   120
               TabIndex        =   114
               Top             =   3600
               Width           =   9495
            End
            Begin VB.Line LineConfig 
               Index           =   5
               X1              =   0
               X2              =   9720
               Y1              =   3480
               Y2              =   3480
            End
            Begin VB.Label LabelConfigurantions 
               AutoSize        =   -1  'True
               Caption         =   "Observaçoes nos Relatórios"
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
               Left            =   120
               TabIndex        =   110
               Top             =   960
               Width           =   2580
            End
            Begin VB.Label LabelConfigurantions 
               AutoSize        =   -1  'True
               Caption         =   "Texto de Propaganda nos Relatórios"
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
               Index           =   0
               Left            =   120
               TabIndex        =   109
               Top             =   360
               Width           =   3330
            End
         End
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Preview"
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
            Height          =   4095
            Index           =   0
            Left            =   -74880
            TabIndex        =   107
            ToolTipText     =   "Efeitos são definicoes que devem ser colocar tanto na tela como no papel."
            Top             =   480
            Width           =   9615
            Begin VB.CheckBox cheReportPreview 
               Caption         =   "Gerar Cheque direto no Impresso"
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
               Left            =   120
               TabIndex        =   51
               Top             =   600
               Width           =   4440
            End
            Begin VB.CheckBox cheReportPreview 
               Caption         =   "Gerar Etiqueta direto no Envelope"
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
               Index           =   0
               Left            =   120
               TabIndex        =   50
               Top             =   360
               Width           =   4440
            End
            Begin VB.Label LabelAmbiente 
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Index           =   6
               Left            =   120
               TabIndex        =   115
               Top             =   3600
               Width           =   9495
            End
            Begin VB.Line LineConfig 
               Index           =   6
               X1              =   0
               X2              =   9720
               Y1              =   3480
               Y2              =   3480
            End
         End
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Propriedades"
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
            Height          =   4095
            Index           =   5
            Left            =   120
            TabIndex        =   91
            Top             =   480
            Width           =   9615
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de fechamento da janela do relatório"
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
               Index           =   0
               Left            =   120
               TabIndex        =   32
               ToolTipText     =   "Habilita o botão de fechamento do relatório."
               Top             =   360
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de exportação de relatório."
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
               Left            =   120
               TabIndex        =   33
               ToolTipText     =   "Ferramenta de exportação.   Permite exportar para várias extensões."
               Top             =   600
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Árvore para grupo de informações."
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
               Left            =   120
               TabIndex        =   34
               ToolTipText     =   $"Tools_Configurations.frx":200E
               Top             =   840
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Barra de controle de navegação entre páginas."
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
               Left            =   120
               TabIndex        =   35
               ToolTipText     =   "Permite navegar entre as páginas do relatório."
               Top             =   1080
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão para impressão do relatório."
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
               Left            =   120
               TabIndex        =   36
               ToolTipText     =   "Libera o botão de impressão para que o usuário possa iniciar uma impressão em impressora padrão."
               Top             =   1320
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Exibir barra de processo."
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
               Left            =   120
               TabIndex        =   37
               ToolTipText     =   "Permite acompanhar os trabalho de processamento da informação pelo usuário com uma barra de progresso."
               Top             =   1560
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de atualização do relatório."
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
               Left            =   120
               TabIndex        =   38
               ToolTipText     =   $"Tools_Configurations.frx":2097
               Top             =   1800
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Exibir barra de operação de pesquisa."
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
               Left            =   120
               TabIndex        =   39
               ToolTipText     =   "Permite uma serie de ferramentas para pesquisa e busca dentro do relatório."
               Top             =   2040
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de pesquisa personaliza."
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
               Left            =   120
               TabIndex        =   40
               ToolTipText     =   "Permite iniciar uma pesquisa personalizada de informações no relatório."
               Top             =   2280
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de construção de filtro para o relatório."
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
               Left            =   120
               TabIndex        =   41
               ToolTipText     =   $"Tools_Configurations.frx":2155
               Top             =   2520
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de parar processo em execução."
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
               Left            =   120
               TabIndex        =   42
               ToolTipText     =   "Permite parar processo em andamento."
               Top             =   2760
               Width           =   4635
            End
            Begin VB.CheckBox cheReportPropriedades 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Botão de Zoom."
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
               Left            =   120
               TabIndex        =   43
               ToolTipText     =   "Permite aumentar o zoom para visualizar melhor algum detalhe em questão no relatório."
               Top             =   3000
               Width           =   4635
            End
            Begin VB.Label LabelAmbiente 
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   495
               Index           =   3
               Left            =   120
               TabIndex        =   112
               Top             =   3600
               Width           =   9495
            End
            Begin VB.Line LineConfig 
               Index           =   3
               X1              =   0
               X2              =   9720
               Y1              =   3480
               Y2              =   3480
            End
         End
      End
   End
   Begin MSComDlg.CommonDialog CommonDialogConfig 
      Left            =   6690
      Top             =   600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList ImageListIcon 
      Left            =   0
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":21F9
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":264D
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":88F5
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":8D49
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":AE85
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tools_Configurations.frx":10AA9
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   54
      Top             =   6420
      Width           =   10170
      _ExtentX        =   17939
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   5
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tools_Configurations.frx":10EFD
            Text            =   "F4_Relatorios"
            TextSave        =   "F4_Relatorios"
            Object.ToolTipText     =   "Imprimir a configuração.  [F4]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tools_Configurations.frx":117D9
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar as alterações feitas.  [F7]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tools_Configurations.frx":11C2D
            Text            =   "F8_Novo"
            TextSave        =   "F8_Novo"
            Object.ToolTipText     =   "Limpar as para uma nova configuração. [F8]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Tools_Configurations.frx":17ED5
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair das Configurações.  [ESC]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3528
            MinWidth        =   3528
            Picture         =   "Tools_Configurations.frx":18329
            Object.ToolTipText     =   "Configuração atual. / Quantidade de registro."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tooConfiguracao 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   55
      Top             =   0
      Width           =   10170
      _ExtentX        =   17939
      _ExtentY        =   1482
      ButtonWidth     =   1429
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageListIcon"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyPrinter"
            Description     =   "bPrinter"
            Object.ToolTipText     =   "Listagem das Configurações.  [F4]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Description     =   "bSave"
            Object.ToolTipText     =   "Gravar  e/ou Alterar as configurações.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Description     =   "bNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova configuração.   [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Borracha"
            Key             =   "keyRubber"
            Description     =   "bRubber"
            Object.ToolTipText     =   "Limpar aba atual.  [F9]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyToLeave"
            Description     =   "bSair"
            Object.ToolTipText     =   "Sair da Configuração.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "ToolsConfigurations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstCentroCusto As New ADODB.Recordset
Dim rstConfigurandoFormaPagamento As New ADODB.Recordset
Dim SqlViewFormaPagamento As String

Dim lLoadAlinea As Boolean

Dim xPath As Integer
Dim GoNow As Boolean

Dim CountAll As Integer
Dim Controles As Control

Dim HeWasRecorded As Boolean
Dim FlagBancoDeDados As Boolean
Dim FlagConfig As Boolean
Dim LiFormaPagamentoID As ListItem

Dim VersionTheForm As String

Private Sub SViewFormaPagamento()
        Dim Criterio As String
        
        Let Criterio = "ID_FormaPagamento=" & Trim(Mid((ListViewFormaPagamento.SelectedItem.Key), 4, Len(ListViewFormaPagamento.SelectedItem.Key) - 3))
        
        With rstConfigurandoFormaPagamento
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then
                  !FlagNoExclude = Not !FlagNoExclude
                  .Update
               End If
        End With
        
        SOpenTable SqlViewFormaPagamento, True
        SListViewFormaPagamento
End Sub

Private Sub SListViewFormaPagamento()
        S_Message "Cria o cabecalho..."
                    With ListViewFormaPagamento
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "FormaPagamento", 4900, lvwColumnLeft
                           .ColumnHeaders.Add , , "Excluir ?", 1000, lvwColumnCenter
                     End With
                     
        S_Message "Carga de registro..."
                     With rstConfigurandoFormaPagamento
                            If .RecordCount > 0 Then
                               .MoveLast
                               .MoveFirst
                               Do While Not .EOF
                                           Set LiFormaPagamentoID = ListViewFormaPagamento.ListItems.Add(, "ID" & Str(!ID_FormaPagamento), !ID_FormaPagamento)
                                           LiFormaPagamentoID.SubItems(1) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                           LiFormaPagamentoID.SubItems(2) = IIf(!FlagNoExclude, "Sim", "Não")
                                   
                                           .MoveNext
                                Loop
                            End If
                   End With
        
        S_EndOFMessage
End Sub

Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstConfigurandoFormaPagamento.Close
          rstConfigurandoFormaPagamento.Open argView, , adOpenKeyset, adCmdTable
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToReport()
        Dim OldFont
        Dim LineString As String
        Dim InitialPage
        Dim EndPage
        Dim NumberCopy
        
        If MsgBox("A impressão é direta na impressora" & vbCrLf & "Deseja imprimir mesmo assim ?", _
                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                      "Impressão direta...") Then
                      
           OldFont = Printer.FontName   ' Preserva a fonte original.
           Printer.FontName = "Times New Roman"
           Printer.FontSize = 12
           
           With CommonDialogConfig
                  .ShowPrinter
                  InitialPage = .FromPage
                  EndPage = .ToPage
                  NumberCopy = .Copies
           End With
           For CountAll = 1 To NumberCopy
               Printer.Print "ARQUIVO DE CONFIGURAÇÃO"
               Printer.Print "Data: " & Format(Date, cMaskDateFour) & " - " & time
               Printer.Print String(20, "-")
               
               Open (App.Path & "\Inicializador.ini") For Input As #1
               Do While Not EOF(1)
                           Line Input #1, LineString
                           Printer.Print LineString
              Loop
              Printer.Print String(20, "-")
              Printer.Print "Metalurgica Reisam"
              Printer.EndDoc
              Close #1
           Next
           
           MsgBox "Impressão terminada...", vbOKOnly, "Impressão."
        End If
End Sub

Private Sub SToNew()
          If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
          Else
             On Error GoTo errGoSToNew
          End If
        
          For CountAll = 0 To cheToShow.Count - 1
               cheToShow(CountAll).Value = 0
          Next
          
          For CountAll = 0 To cheAction.Count - 1
               cheAction(CountAll).Value = 0
          Next
          optPositioning(2).Value = True
        
          For CountAll = 0 To cheValidation.Count - 1
               cheValidation(CountAll).Value = 0
          Next
               
          For CountAll = 0 To cheReportPreview.Count - 1
               cheReportPreview(CountAll).Value = 0
          Next
          'optDestination(0).Value = True
          'txtCopy.Text = vbNullString
          'txtComment.Text = vbNullString
          'txtHeadingStandard.Text = vbNullString
               
          txtPath(0).Text = vbNullString
          txtPath(1).Text = vbNullString
          txtPath(2).Text = vbNullString

          txtPath(3).Text = vbNullString
               
          LabelColor(0).Caption = vbNullString
          LabelColor(1).Caption = vbNullString
          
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

Private Sub SRubber()
        Select Case SSTabConfig.Tab
               Case 0
                    'Limpando aba Ambiente...
                    For CountAll = 0 To cheToShow.Count - 1
                        cheToShow(CountAll).Value = 0
                    Next
                    For CountAll = 0 To cheAction.Count - 1
                        cheAction(CountAll).Value = 0
                    Next
                    optPositioning(2).Value = True
               Case 1
                    'Limpando aba Flag...
                    For CountAll = 0 To cheValidation.Count - 1
                        cheValidation(CountAll).Value = 0
                    Next
               Case 2
                    'Limpando aba Preview de Relatórios...
                    For CountAll = 0 To cheReportPreview.Count - 1
                        cheReportPreview(CountAll).Value = 0
                    Next
                    'optDestination(0).Value = True
                    'txtCopy.Text = vbNullString
                    'txtComment.Text = vbNullString
                    'txtHeadingStandard.Text = vbNullString
               Case 3
                    txtPath(0).Text = vbNullString
                    txtPath(1).Text = vbNullString
                    txtPath(2).Text = vbNullString
               Case 4
                    txtPath(3).Text = vbNullString
               Case 5
                    LabelColor(0).Caption = vbNullString
                    LabelColor(1).Caption = vbNullString
        End Select
End Sub

Private Sub SQualifyingColors()
        For Each Controles In Me.Controls
             If TypeOf Controles Is CheckBox Then
                If Controles.Value Then
                   Controles.ForeColor = &HFF0000
                Else
                   Controles.ForeColor = &H800000
                End If
            End If
        Next
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        ' Information
        S_WriteINI App.Path & "\Inicializador.ini", "Information", "InformationDatesExecution", Format(Date, cMaskDateTwo)
        S_WriteINI App.Path & "\Inicializador.ini", "Information", "InformationVersion", CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
        
        'Environment - Flag to show
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowApresentation", cheToShow(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowBarOfShortcut", cheToShow(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowShortcutKeyboardKeys", cheToShow(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic", cheToShow(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowButtonEmail", cheToShow(4).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard", cheToShow(5).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowWindowsWithEffect", cheToShow(6).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo", cheToShow(7).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode", cheToShow(8).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation", cheToShow(9).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowGridMain", cheToShow(10).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNewCode", cheToShow(11).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate", cheToShow(12).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut", cheToShow(13).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowHelpFields", cheToShow(14).Value
        
        'Environment - Climatização
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionToAskForBackup", cheAction(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionInformSpaceInHD", cheAction(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionFileEspiao", cheAction(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionToShowBar", cheAction(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionStartWindows", cheAction(4).Value
        'Environment - Posicionamento
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionRegisterPositioning", cheAction(5).Value
        'Environment - Gravação
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeRecordAny", cheAction(6).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeFieldLast", cheAction(7).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionChangeFileLog", cheAction(8).Value
        'Environment - Padronização
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionLettersUpper", cheAction(9).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionRemoveAccentedCharacters", cheAction(10).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Action", "ActionResearchCep", cheAction(11).Value

        ' Positioning
        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningFirstRegister", optPositioning(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningLastRegister", optPositioning(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Positioning", "PositioningCurrentRegister", optPositioning(2).Value

        'Holiday
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayBefore", optHoliday(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayAfter", optHoliday(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayToAccept", optHoliday(2).Value

        'Validation
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCnpj", cheValidation(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCpf", cheValidation(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationEmail", cheValidation(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCard", cheValidation(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationStateRegistration ", cheValidation(4).Value

        'Report - Propriedades
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesCloseButton", cheReportPropriedades(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesExportButton", cheReportPropriedades(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesGroupTree", cheReportPropriedades(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesNavigationControls", cheReportPropriedades(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesPrintButton", cheReportPropriedades(4).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesProgressControl", cheReportPropriedades(5).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesRefreshButton", cheReportPropriedades(6).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchControl", cheReportPropriedades(7).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchExpertButton", cheReportPropriedades(8).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSelectExpertButton", cheReportPropriedades(9).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesStopButton", cheReportPropriedades(10).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesZoomControl", cheReportPropriedades(11).Value
        'Report - Efeitos
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayZebrarDetails", cheReportEfeitos(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayLogotipo", cheReportEfeitos(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectLogotipoPath", txtLocalDaLogomarca.Text
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayPathEstructure", cheReportEfeitos(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayWindowsMax", cheReportEfeitos(3).Value
        'Report - Parametrizacao
        S_WriteINI App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterMarketing", txtReportParametrizacao(0).Text
        S_WriteINI App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterObservation", txtReportParametrizacao(1).Text
        'Report - Preview
        S_WriteINI App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectLabelInTheEnvelope", cheReportPreview(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectCheckInThePrintedPaper", cheReportPreview(1).Value
        
        'Path
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "DataBase", IIf(Trim(txtPath(0).Text) = vbNullString, App.Path, txtPath(0).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "StructureReport", IIf(Trim(txtPath(1).Text) = vbNullString, App.Path, txtPath(1).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "SystemOfHelp", IIf(Trim(txtPath(2).Text) = vbNullString, App.Path, txtPath(2).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "CopyArea", IIf(Trim(txtPath(3).Text) = vbNullString, App.Path, txtPath(3).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "ImageArea", IIf(Trim(txtPath(4).Text) = vbNullString, App.Path, txtPath(4).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "TextStructure", IIf(Trim(txtPath(5).Text) = vbNullString, App.Path, txtPath(5).Text)
        S_WriteINI App.Path & "\Inicializador.ini", "Path", "MainLogo", IIf(Trim(txtPath(5).Text) = vbNullString, App.Path, txtPath(6).Text)
        
        'Color
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorGoFocus", IIf(Trim(LabelColor(0).Caption) = vbNullString, vbYellow, LabelColor(0).Caption)
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorLostFocus", IIf(Trim(LabelColor(1).Caption) = vbNullString, vbWhite, LabelColor(1).Caption)
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorCellCurrent", IIf(Trim(LabelColor(2).Caption) = vbNullString, vbWhite, LabelColor(2).Caption)
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorFirstZebrado", IIf(Trim(LabelColor(2).Caption) = vbNullString, vbWhite, LabelColor(3).Caption)
        S_WriteINI App.Path & "\Inicializador.ini", "Color", "ColorSecontZebrado", IIf(Trim(LabelColor(2).Caption) = vbNullString, vbWhite, LabelColor(4).Caption)

        'Parameters
        S_WriteINI App.Path & "\Inicializador.ini", "Parameters", "ExitEmail", txtSaida.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Parameters", "DoorEmail", txtPorta.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Parameters", "UserName", TxtUsuario.Text
        S_WriteINI App.Path & "\Inicializador.ini", "Parameters", "PasswordEmail", F_EncryptText(TxtSenha.Text, "PassWord")

        'Estoque
        S_WriteINI App.Path & "\Inicializador.ini", "Product", "ProductControl ", cheEstoque(0).Value
        
        'Notas Fiscais
        S_WriteINI App.Path & "\Inicializador.ini", "NF", "LastNumberNF ", txtLastNumberNF.Text
        
        Let GoNow = False
        tooConfiguracao.Buttons(3).Enabled = GoNow
        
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

Private Sub SConfiguracoes()
          On Error GoTo errSConfiguracoes
        
        'Environment - Flag to show
        cheToShow(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowApresentation"), 1, 0)
        cheToShow(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowBarOfShortcut"), 1, 0)
        cheToShow(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowShortcutKeyboardKeys"), 1, 0)
        cheToShow(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic"), 1, 0)
        cheToShow(4).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowButtonEmail"), 1, 0)
        cheToShow(5).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard"), 1, 0)
        cheToShow(6).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowWindowsWithEffect"), 1, 0)
        cheToShow(7).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo"), 1, 0)
        cheToShow(8).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode"), 1, 0)
        cheToShow(9).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation"), 1, 0)
        cheToShow(10).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowGridMain"), 1, 0)
        cheToShow(11).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNewCode"), 1, 0)
        cheToShow(12).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate"), 1, 0)
        cheToShow(13).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut"), 1, 0)
        cheToShow(14).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowHelpFields"), 1, 0)

        'Environment - Climatização
        cheAction(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionToAskForBackup"), 1, 0)
        cheAction(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionInformSpaceInHD"), 1, 0)
        cheAction(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionFileEspiao"), 1, 0)
        cheAction(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionToShowBar"), 1, 0)
        cheAction(4).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionStartWindows"), 1, 0)
        
        'Environment - Posicionamento
        cheAction(5).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionRegisterPositioning"), 1, 0)
        
        'Environment - Gravação
        cheAction(6).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionChangeRecordAny"), 1, 0)
        cheAction(7).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionChangeFieldLast"), 1, 0)
        cheAction(8).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionChangeFileLog"), 1, 0)

        'Environment - Padronização
        cheAction(9).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionLettersUpper"), 1, 0)
        cheAction(10).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionRemoveAccentedCharacters"), 1, 0)
        cheAction(11).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Action", "ActionResearchCep"), 1, 0)

        ' Positioning
        optPositioning(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningFirstRegister"), 1, 0)
        optPositioning(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningLastRegister"), 1, 0)
        optPositioning(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Positioning", "PositioningCurrentRegister"), 1, 0)

        'Holiday
        optHoliday(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayBefore"), 1, 0)
        optHoliday(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayAfter"), 1, 0)
        optHoliday(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Holiday", "HolidayToAccept"), 1, 0)

        'Validation
        cheValidation(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationCnpj"), 1, 0)
        cheValidation(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationCpf"), 1, 0)
        cheValidation(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationEmail"), 1, 0)
        cheValidation(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationCard"), 1, 0)
        cheValidation(4).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Validation", "ValidationStateRegistration"), 1, 0)

        'Report - Propriedades
        cheReportPropriedades(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesCloseButton"), 1, 0)
        cheReportPropriedades(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesExportButton"), 1, 0)
        cheReportPropriedades(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesGroupTree"), 1, 0)
        cheReportPropriedades(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesNavigationControls"), 1, 0)
        cheReportPropriedades(4).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesPrintButton"), 1, 0)
        cheReportPropriedades(5).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesProgressControl"), 1, 0)
        cheReportPropriedades(6).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesRefreshButton"), 1, 0)
        cheReportPropriedades(7).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchControl"), 1, 0)
        cheReportPropriedades(8).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSearchExpertButton"), 1, 0)
        cheReportPropriedades(9).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesSelectExpertButton"), 1, 0)
        cheReportPropriedades(10).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesStopButton"), 1, 0)
        cheReportPropriedades(11).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportProperties", "ReportPropertiesZoomControl"), 1, 0)
        'Report - Efeitos
        cheReportEfeitos(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayZebrarDetails"), 1, 0)
        cheReportEfeitos(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayLogotipo"), 1, 0)
        txtLocalDaLogomarca.Visible = IIf(cheReportEfeitos(1).Value = 1, True, False)
        ButtonCommPath(7).Visible = IIf(cheReportEfeitos(1).Value = 1, True, False)
        txtLocalDaLogomarca.Text = F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectLogotipoPath")
        If Dir$(txtLocalDaLogomarca.Text) <> vbNullString Then ImageReport.Picture = LoadPicture(txtLocalDaLogomarca.Text)
        cheReportEfeitos(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayPathEstructure"), 1, 0)
        cheReportEfeitos(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportEffect", "ReportEffectDisplayWindowsMax"), 1, 0)
        'Report - Parametrização
        txtReportParametrizacao(0).Text = F_ReadINI(App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterMarketing")
        txtReportParametrizacao(1).Text = F_ReadINI(App.Path & "\Inicializador.ini", "ReportParameter", "ReportParameterObservation")
        'Report - Preview
        cheReportPreview(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectLabelInTheEnvelope"), 1, 0)
        cheReportPreview(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "ReportPreview", "ReportPreviewToGenerateDirectCheckInThePrintedPaper"), 1, 0)
        
        'Path
        txtPath(0).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "DataBase")
        txtPath(1).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "StructureReport")
        txtPath(2).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "SystemOfHelp")
        txtPath(3).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "CopyArea")
        txtPath(4).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "ImageArea")
        txtPath(5).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "TextStructure")
        txtPath(6).Text = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "MainLogo")

        'Color
        LabelColor(0).Caption = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorGoFocus")
        LabelColor(0).BackColor = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorGoFocus")
        LabelColor(1).Caption = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorLostFocus")
        LabelColor(1).BackColor = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorLostFocus")
        LabelColor(2).Caption = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorCellCurrent")
        LabelColor(2).BackColor = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorCellCurrent")
        LabelColor(3).Caption = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorFirstZebrado")
        LabelColor(3).BackColor = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorFirstZebrado")
        LabelColor(4).Caption = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorSecontZebrado")
        LabelColor(4).BackColor = F_ReadINI(App.Path & "\Inicializador.ini", "Color", "ColorSecontZebrado")

        'Parameters
        txtSaida.Text = F_ReadINI(App.Path & "\Inicializador.ini", "Parameters", "ExitEmail")
        txtPorta.Text = Val(F_ReadINI(App.Path & "\Inicializador.ini", "Parameters", "DoorEmail"))
        TxtUsuario.Text = F_ReadINI(App.Path & "\Inicializador.ini", "Parameters", "UserName")
        
        'Product
        cheEstoque(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Product", "ProductControl"), 1, 0)

        'Notas Fiscais
        txtLastNumberNF.Text = F_ReadINI(App.Path & "\Inicializador.ini", "NF", "LastNumberNF")

        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub ButtonCommPath_Click(Index As Integer)
        'Procurando caminho dos arquivos de base de dados..."
        With CommonDialogConfig
               .DialogTitle = "Indique onde esta Instalado a Base de Dados/Relatórios do HBSLoc"
               .InitDir = App.Path
        
               Select Case Index
                        Case 0: .FileName = "*.mdb"
                        Case 1: .FileName = "*.rpt"
                        Case 2: .FileName = "*.hlp"
                        Case 3: .FileName = "*.*"
                        Case 4: .FileName = "*.*"
                        Case 5: .FileName = "*.txt"
                        Case 6: .FileName = "*.*"
                        Case 7: .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
                End Select
                .Action = 2
            
                If Not .CancelError Then
                   Select Case Index
                            Case 0: txtPath(0).Text = .FileName
                            Case 1: txtPath(1).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 2: txtPath(2).Text = .FileName
                            Case 3: txtPath(3).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 4: txtPath(4).Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 5: txtPath(5).Text = .FileName
                            Case 6: txtPath(6).Text = .FileName
                            Case 7: txtLocalDaLogomarca.Text = .FileName
                    End Select
               End If
      End With
End Sub

Private Sub ButtonColor_Click(Index As Integer)
          With CommonDialogConfig
                 .ShowColor
                 LabelColor(Index).Caption = .Color
                 LabelColor(Index).BackColor = .Color
          End With
End Sub

Private Sub ButtonFolder_Click(Index As Integer)
         Select Case Index
                  Case 0, 1
                          txtPath(Index).Text = FileConfig.Path & "\" & FileConfig.FileName
                  Case Else
                         txtPath(Index).Text = FileConfig.Path
         End Select
End Sub

Private Sub cheAction_Click(Index As Integer)
        If Index = 4 Then
           FrameConfiguracoes(7).Visible = cheAction(5).Value
        End If
        
        'Habilitando Flag...
        SQualifyingColors
        
        LabelAmbiente(1).Caption = cheAction(Index).ToolTipText
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheLogoTipo_Click()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub CheckCheques_Click(Index As Integer)
        'Habilitando Flag...
        SQualifyingColors
        
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheAction_GotFocus(Index As Integer)
          LabelAmbiente(1).Caption = cheAction(Index).ToolTipText
End Sub

Private Sub chePreview_Click(Index As Integer)
        'Habilitando Flag...
        SQualifyingColors
        
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheEstoque_Click(Index As Integer)
          Dim Form As Form
          
          'Habilitando Flag..."
          SQualifyingColors
        
          LabelEstoque(0).Caption = cheEstoque(Index).ToolTipText
        
          Let GoNow = True
          tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheReportEfeitos_Click(Index As Integer)
        'Habilitando Flag..."
        SQualifyingColors
        
        If Index = 1 Then
           txtLocalDaLogomarca.Visible = cheReportEfeitos(Index).Value
           ButtonCommPath(7).Visible = cheReportEfeitos(Index).Value
        End If
        LabelAmbiente(4).Caption = cheReportEfeitos(Index).ToolTipText
        
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheReportEfeitos_GotFocus(Index As Integer)
          LabelAmbiente(4).Caption = cheReportEfeitos(Index).ToolTipText
End Sub

Private Sub cheReportPreview_Click(Index As Integer)
        'Habilitando Flag..."
        SQualifyingColors
        
        LabelAmbiente(6).Caption = cheReportPreview(Index).ToolTipText
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheReportPreview_GotFocus(Index As Integer)
          LabelAmbiente(6).Caption = cheReportPreview(Index).ToolTipText
End Sub

Private Sub cheReportPropriedades_Click(Index As Integer)
        'Habilitando Flag..."
        SQualifyingColors
        
        LabelAmbiente(3).Caption = cheReportPropriedades(Index).ToolTipText
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheReportPropriedades_GotFocus(Index As Integer)
          LabelAmbiente(3).Caption = cheReportPropriedades(Index).ToolTipText
End Sub

Private Sub cheToShow_Click(Index As Integer)
          Dim Form As Form
          
          'Habilitando Flag..."
          SQualifyingColors
        
          'Action Run Time
          Select Case Index
                   Case 2
                          For Each Form In Forms
                               If LCase(Form.Name) <> "HBSLoc" Then
                                  Form.StatusBarShotCut.Visible = IIf(cheToShow(Index).Value = 1, True, False)
                                  If cheToShow(Index).Value = 1 Then
                                     If Not IniToShowShortcutKeyboardKeys Then Form.Height = Form.Height + Form.StatusBarShotCut.Height
                                  Else
                                      Form.Height = Form.Height - Form.StatusBarShotCut.Height
                                  End If
                               End If
                           Next
          End Select
          LabelAmbiente(0).Caption = cheToShow(Index).ToolTipText
        
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheToShow_GotFocus(Index As Integer)
          LabelAmbiente(0).Caption = cheToShow(Index).ToolTipText
End Sub

Private Sub cheValidation_Click(Index As Integer)
        'Habilitando Flag..."
        SQualifyingColors
        
        LabelAmbiente(2).Caption = cheValidation(Index).ToolTipText
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub ComComplemento_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub cheValidation_GotFocus(Index As Integer)
          LabelAmbiente(2).Caption = cheValidation(Index).ToolTipText
End Sub

Private Sub DirConfig_Change()
          FileConfig.Path = DirConfig.Path
End Sub

Private Sub DriveConfig_Change()
          DirConfig.Path = DriveConfig.Drive
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
               Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                       If Not FlagConfig Then
                          SSTabConfig.Tab = Choose(SSTabConfig.Tab + 1, 1, 2, 3, 4, 5, 6, 7, 8, 0)
                          If SSTabConfig.Tab = 3 Then Let FlagConfig = True
                       Else
                          If SSTabReport.Tab = 3 Then Let FlagConfig = False
                          SSTabReport.Tab = Choose(SSTabReport.Tab + 1, 1, 2, 3, 0)
                       End If
        End Select
End Sub

Private Sub Form_Load()
'        On Error GoTo errConfiguracoes
        
        Let VersionTheForm = "V1.0.0 - Configurações do Sistema"
        S_Message "IniAcionando Janela de Clientes..."
                        S_CenterFormsSon HBSLoc, Me, 800
                        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                        Me.Caption = VersionTheForm
                        Show
                        
        SSTabConfig.Tab = 0
        If Dir(App.Path & "\Inicializador.ini") <> Empty Then
           SConfiguracoes
        Else
           SToSave
        End If
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
        
        SQualifyingColors
        cheToShow(0).SetFocus
        Let FlagBancoDeDados = False
        
        S_Message "Verificando se existe arquivo..."
                    If Not F_ResearchTables("Tabela_FormaPagamento") Then
                       S_ErroBox "Tabela não existe...", "A tabela FormaPagamento não existe no banco de dados atual...", "Verificação de Tabelas..."
                       Exit Sub
                    End If
        
        S_Message "Estabelecendo Senteça de conexão..."
                    Let SqlViewFormaPagamento = "Select * From Tabela_FormaPagamento " & _
                                                             "Where ((Tabela_FormaPagamento.FlagExclusao)=False) " & _
                                                             "Order By Tabela_FormaPagamento.Descricao"
                    SOpenTable SqlViewFormaPagamento, False
                    SListViewFormaPagamento
                    
        S_EndOFMessage
        Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        rstConfigurandoFormaPagamento.Close
        Set rstConfigurandoFormaPagamento = Nothing
        
        'defining auto writing
        If GoNow Then
           If MsgBox("Deseja gravar as configurações feitas ?", _
                         vbExclamation + vbYesNo, _
                         "Pedido de Gravação...") = vbYes Then SToSave
        End If
        S_ErroBox "Houve Atualização no arquivo de Inicialização...", _
                      "Passará a vigorar para todo o sistema do ponto em que esta parado na tela...", _
                      "Atualização do Sistema..."
        S_LoadINI
         
        If FlagBancoDeDados Then
           S_ErroBox "Houve Atualização no apontamento do BANCO DE DADOS...", _
                         "O Sistema será abortado para iniciar com o novo caminho do Banco de Dados...", _
                         "Atualização do Sistema..."
           End
         End If
End Sub

Private Sub LabelColor_Change(Index As Integer)
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub LabelColor_Click(Index As Integer)
          With CommonDialogConfig
                 .ShowColor
                 LabelColor(Index).Caption = .Color
                 LabelColor(Index).BackColor = .Color
          End With
End Sub

Private Sub optDestination_Click(Index As Integer)
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub ListViewFormaPagamento_DblClick()
        SViewFormaPagamento
End Sub

Private Sub ListViewFormaPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewFormaPagamento
End Sub

Private Sub optHoliday_Click(Index As Integer)
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub optHoliday_GotFocus(Index As Integer)
          LabelAmbiente(2).Caption = optHoliday(Index).ToolTipText
End Sub

Private Sub optPositioning_Click(Index As Integer)
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub SSTabConfig_Click(PreviousTab As Integer)
          Select Case SSTabConfig.Tab
                    Case 0: cheToShow(0).SetFocus
                    Case 1: cheAction(0).SetFocus
                    Case 2: cheValidation(0).SetFocus
                    Case 3: SSTabReport.Tab = 0: cheReportPropriedades(0).SetFocus
                    Case 4: txtPath(0).SetFocus
                    Case 5: ButtonColor(0).SetFocus
                    Case 6: txtSaida.SetFocus
          End Select
End Sub

Private Sub tooConfiguracao_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyPrinter": SToReport
               Case "keySave": SToSave
               Case "keyNew": SToNew
               Case "keyRubber": SRubber
               Case "keyToLeave": Unload ToolsConfigurations
        End Select
End Sub

Private Sub txtComment_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtContadorReport_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtCopy_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtDayOfExpiration_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabConfig.Tab = SSTabConfig + 1
           cheReportPreview(0).SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtHeadingStandard_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtLastNumberNF_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtLastNumberNF_GotFocus()
          With txtLastNumberNF
                .SelLength = .MaxLength
                .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtLastNumberNF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtLastNumberNF_LostFocus()
        txtLastNumberNF.BackColor = IniColorLostFocus
End Sub

'Private Sub txtLocalDaLogomarca_Change()
'             With txtLocalDaLogomarca
'                    If Trim(.Text) <> vbNullString Then
'                       If Dir$(.Text) <> vbNullString Then imageReport.Picture = LoadPicture(.Text)
'                    Else
'                        imageReport.Picture = LoadPicture()
'                    End If
'             End With
'End Sub
'
'Private Sub txtLocalDaLogomarca_GotFocus()
'          With txtLocalDaLogomarca
'                .SelLength = .MaxLength
'                .BackColor = IniColorGoFocus
'          End With
'End Sub
'
'Private Sub txtLocalDaLogomarca_LostFocus()
'         txtLocalDaLogomarca.BackColor = IniColorLostFocus
'End Sub

Private Sub txtPath_Change(Index As Integer)
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
        If Index = 0 Then
           SSTabConfig.TabEnabled(5) = Len(txtPath(0).Text) > 0
           'Let FlagBancoDeDados = True
        End If
End Sub

Private Sub txtPath_GotFocus(Index As Integer)
        txtPath(Index).SelLength = txtPath(Index).MaxLength
        txtPath(Index).BackColor = IniColorGoFocus
End Sub

Private Sub txtPath_LostFocus(Index As Integer)
        txtPath(Index).BackColor = IniColorLostFocus
End Sub

Private Sub txtPorta_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtPorta_GotFocus()
          txtPorta.SelLength = txtPorta.MaxLength
          txtPorta.BackColor = IniColorGoFocus
End Sub

Private Sub txtPorta_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
              TxtUsuario.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPorta_LostFocus()
          txtPorta.BackColor = IniColorLostFocus
End Sub

Private Sub txtReportParametrizacao_Change(Index As Integer)
          LabelAmbiente(5).Caption = txtReportParametrizacao(Index).ToolTipText
End Sub

Private Sub txtReportParametrizacao_GotFocus(Index As Integer)
          With txtReportParametrizacao(Index)
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtReportParametrizacao_KeyPress(Index As Integer, KeyAscii As Integer)
           If KeyAscii = vbKeyReturn Then
              If txtReportParametrizacao.Count < Index Then
                 txtReportParametrizacao(Index + 1).SetFocus
              Else
                 SSTabReport.Tab = SSTabReport.Tab + 1
              End If
           End If
End Sub

Private Sub txtReportParametrizacao_LostFocus(Index As Integer)
          txtReportParametrizacao(Index).BackColor = IniColorLostFocus
End Sub

Private Sub txtSaida_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub txtSaida_GotFocus()
         txtSaida.SelLength = txtSaida.MaxLength
         txtSaida.BackColor = IniColorGoFocus
End Sub

Private Sub txtSaida_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtPorta.SetFocus
End Sub

Private Sub txtSaida_LostFocus()
          txtSaida.BackColor = IniColorLostFocus
End Sub

Private Sub TxtSenha_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub TxtSenha_GotFocus()
         TxtSenha.SelLength = TxtSenha.MaxLength
         TxtSenha.BackColor = IniColorGoFocus
End Sub

Private Sub txtSenha_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabConfig.Tab = SSTabConfig + 1
           cheEstoque(0).SetFocus
        End If
End Sub

Private Sub TxtSenha_LostFocus()
        TxtSenha.BackColor = IniColorLostFocus
End Sub

Private Sub TxtUsuario_Change()
        Let GoNow = True
        tooConfiguracao.Buttons(3).Enabled = GoNow
End Sub

Private Sub TxtUsuario_GotFocus()
         TxtUsuario.SelLength = TxtUsuario.MaxLength
         TxtUsuario.BackColor = IniColorGoFocus
End Sub

Private Sub TxtUsuario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtSenha.SetFocus
End Sub

Private Sub TxtUsuario_LostFocus()
        TxtUsuario.BackColor = IniColorLostFocus
End Sub

