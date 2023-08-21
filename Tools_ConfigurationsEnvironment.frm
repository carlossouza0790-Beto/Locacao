VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{F4D98A18-8274-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mcpbarv2.ocx"
Begin VB.Form ToolsConfigurationsEnvironment 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Configuração do Ambiente"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10005
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   10005
   ShowInTaskbar   =   0   'False
   Begin prjmcpbar.mcpbar mcpbarProgress 
      Height          =   255
      Left            =   120
      Top             =   4920
      Visible         =   0   'False
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   450
      BorderStyle     =   0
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
      Value           =   1
   End
   Begin mccommandv102.mcroundbutton mcroundbutton 
      Height          =   495
      Left            =   8520
      TabIndex        =   26
      Top             =   4920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   873
      Caption         =   "Grava e &Sair >>"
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
   Begin TabDlg.SSTab SSTabEnvironment 
      Height          =   3975
      Left            =   0
      TabIndex        =   21
      Top             =   915
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7011
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Ambiente"
      TabPicture(0)   =   "Tools_ConfigurationsEnvironment.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameConfiguracoes(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Validações"
      TabPicture(1)   =   "Tools_ConfigurationsEnvironment.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameConfiguracoes(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameConfiguracoes 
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
         Height          =   3420
         Index           =   1
         Left            =   -74880
         TabIndex        =   23
         Top             =   120
         Width           =   9810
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
            Height          =   1770
            Left            =   3240
            TabIndex        =   25
            Top             =   360
            Width           =   6495
            Begin VB.OptionButton optHoliday 
               Caption         =   "Data para Aceitar o Feriado / Final de Semana"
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
               TabIndex        =   19
               ToolTipText     =   "Data aceita em pleno feriado ou final de semana"
               Top             =   1080
               Width           =   6255
            End
            Begin VB.OptionButton optHoliday 
               Caption         =   "Data para Antes do Feriado / Final de Semana..."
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
               TabIndex        =   17
               ToolTipText     =   "Data é colocada antes do feriado ou final de semana"
               Top             =   360
               Width           =   6255
            End
            Begin VB.OptionButton optHoliday 
               Caption         =   "Data para Depois do Feriado / Final de Semana..."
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
               TabIndex        =   18
               ToolTipText     =   "Data colocada depois do feriado ou final de semana"
               Top             =   720
               Value           =   -1  'True
               Width           =   6255
            End
         End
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
            Left            =   120
            TabIndex        =   24
            Top             =   360
            Width           =   3135
            Begin VB.CheckBox cheValidation 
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
               TabIndex        =   15
               ToolTipText     =   "Validar o cartão de credito..."
               Top             =   1160
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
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
               TabIndex        =   14
               ToolTipText     =   "Validar formação do e-mail..."
               Top             =   900
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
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
               TabIndex        =   13
               ToolTipText     =   "Validar CPF"
               Top             =   630
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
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
               TabIndex        =   12
               ToolTipText     =   "Valida os numeros que compõem o CNPJ..."
               Top             =   360
               Width           =   2955
            End
            Begin VB.CheckBox cheValidation 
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
               MaskColor       =   &H8000000F&
               TabIndex        =   16
               ToolTipText     =   "Validar o cartão de credito..."
               Top             =   1440
               Width           =   2955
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
         Height          =   3420
         Index           =   0
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   9810
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   7
            Left            =   120
            TabIndex        =   7
            ToolTipText     =   "Permite que os combos venham a primeira informação escolhida...."
            Top             =   2040
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   6
            Left            =   120
            TabIndex        =   6
            ToolTipText     =   "Permite que as combos recebam o código refente o assunto em descrição..."
            Top             =   1800
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   4
            Left            =   120
            TabIndex        =   4
            ToolTipText     =   "Exibi em todas as  perguntas/advertencias o botão ""NÂO"" como padrão..."
            Top             =   1320
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   3
            Left            =   120
            TabIndex        =   3
            ToolTipText     =   "Permite Exibir (ligar)  o botão de e-mail nas janela que permitem Enviar/Receber e-mail..."
            Top             =   1080
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
            Caption         =   "Exibir a Lista da caixa Combo;"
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
            ToolTipText     =   "Permite assim que o combo receber o foco, mostrar a sua lista de itens..."
            Top             =   1560
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   2
            Left            =   120
            TabIndex        =   2
            ToolTipText     =   "Permite que os campos datas (vazios) recebam datas atuais para evitar digitação..."
            Top             =   840
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
         Begin VB.CheckBox cheEnvironment 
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
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   8
            Left            =   120
            TabIndex        =   8
            ToolTipText     =   "Permite que o sistema informe o último código que será gerado para o futuro cadastro..."
            Top             =   2280
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   9
            Left            =   120
            TabIndex        =   9
            ToolTipText     =   "Permite que seja exibido o extenso da data com apenas três posição (Ex.: Segunda-Feira = Seg)"
            Top             =   2520
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   10
            Left            =   120
            TabIndex        =   10
            ToolTipText     =   "Exibir o Fantasia (Apelido) dos cadastro que o contém."
            Top             =   2760
            Width           =   4695
         End
         Begin VB.CheckBox cheEnvironment 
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
            Index           =   11
            Left            =   120
            TabIndex        =   11
            ToolTipText     =   "Exibir o Fantasia (Apelido) dos cadastro que o contém."
            Top             =   3000
            Width           =   4695
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   10005
      _ExtentX        =   17648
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
      Picture         =   "Tools_ConfigurationsEnvironment.frx":0038
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   9960
      Y1              =   4800
      Y2              =   4800
   End
End
Attribute VB_Name = "ToolsConfigurationsEnvironment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim GoNow As Boolean

Dim CountAll As Integer
Dim Controles As Control

Dim VersaoWin As String

Private Sub SToExit()
        Unload Me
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
           
           With HBSLoc.diaCaminhos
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

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If


        'Environment - Flag to show
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowApresentation", cheEnvironment(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowBarOfShortcut", cheEnvironment(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic", cheEnvironment(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowButtonEmail", cheEnvironment(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard", cheEnvironment(4).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo", cheEnvironment(5).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode", cheEnvironment(6).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation", cheEnvironment(7).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNewCode", cheEnvironment(8).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate", cheEnvironment(9).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut", cheEnvironment(10).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Environment", "ToShowHelpFields", cheEnvironment(11).Value
        
        'Validation
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCnpj", cheValidation(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCpf", cheValidation(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationEmail", cheValidation(2).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationCard", cheValidation(3).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Validation", "ValidationStateRegistration ", cheValidation(4).Value
        
        'Holiday
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayBefore", optHoliday(0).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayAfter", optHoliday(1).Value
        S_WriteINI App.Path & "\Inicializador.ini", "Holiday", "HolidayToAccept", optHoliday(2).Value
        
        S_EndOFMessage
        SToExit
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

Private Sub SToLoad()
        On Error GoTo errSConfiguracoes
        
        'Environment - Flag to show
        cheEnvironment(0).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowApresentation"), 1, 0)
        cheEnvironment(1).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowBarOfShortcut"), 1, 0)
        cheEnvironment(2).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowDatesAutomatic"), 1, 0)
        cheEnvironment(3).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowButtonEmail"), 1, 0)
        cheEnvironment(4).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNotStandard"), 1, 0)
        cheEnvironment(5).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowListCombo"), 1, 0)
        cheEnvironment(6).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboCode"), 1, 0)
        cheEnvironment(7).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowComboFirstInformation"), 1, 0)
        cheEnvironment(8).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNewCode"), 1, 0)
        cheEnvironment(9).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowExtenseDate"), 1, 0)
        cheEnvironment(10).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowNameShotCut"), 1, 0)
        cheEnvironment(11).Value = IIf(F_ReadINI(App.Path & "\Inicializador.ini", "Environment", "ToShowHelpFields"), 1, 0)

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

        Let GoNow = False
        Exit Sub
        
errSConfiguracoes:
        Resume Next
End Sub

Private Sub cheEnvironment_Click(Index As Integer)
        cheEnvironment(Index).FontBold = cheEnvironment(Index).Value
End Sub

Private Sub cheEnvironment_GotFocus(Index As Integer)
        mctopbannerTela.BannerDescription = cheEnvironment(Index).ToolTipText
End Sub

Private Sub cheEnvironment_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Index + 1 > cheEnvironment.Count - 1 Then
              SSTabEnvironment.Tab = SSTabEnvironment + 1
              cheValidation(0).SetFocus
           Else
              cheEnvironment(Index + 1).SetFocus
           End If
        End If
End Sub

Private Sub cheValidation_Click(Index As Integer)
        cheValidation(Index).FontBold = cheValidation(Index).Value
End Sub

Private Sub cheValidation_GotFocus(Index As Integer)
        mctopbannerTela.BannerDescription = cheValidation(Index).ToolTipText
End Sub

Private Sub cheValidation_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Index + 1 > cheValidation.Count - 1 Then
              optHoliday(0).SetFocus
           Else
              cheValidation(Index + 1).SetFocus
           End If
        End If
End Sub

Private Sub CommandEnvironment_Click()
        SToSave
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF7: SToSave
               Case vbKeyEscape: SToExit
               Case vbKeyControl
                    SSTabEnvironment.Tab = Choose(SSTabEnvironment.Tab + 1, 1, 0)
        End Select
End Sub

Private Sub Form_Load()
'        On Error GoTo errConfiguracoes
        
        Let VersaoWin = "V1.0.0.1 - Configurações Ambientais"
        S_Message "Acionando Configurações de Ambientais..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Configuração Ambientais.", "Configuração de combo, Validações.", False, False
                  Show
                  SSTabEnvironment.Tab = 0
          
          If Dir(App.Path & "\Inicializador.ini") <> Empty Then
             SToLoad
          Else
             SToSave
          End If
        
          SQualifyingColors
          cheEnvironment(0).SetFocus

          S_EndOFMessage
          Exit Sub
        
errConfiguracoes:
          Resume Next
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        S_LoadINI
End Sub

Private Sub tooConfiguracao_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyPrinter": SToReport
               Case "keySave": SToSave
               'Case "keyNew": SToNew
               Case "keyToLeave": SToExit
        End Select
End Sub

Private Sub mcroundbutton_Click()
        SToSave
End Sub

Private Sub optHoliday_Click(Index As Integer)
        Dim CountForHoliday As Integer
        
        For CountForHoliday = 0 To optHoliday.Count - 1
            optHoliday(CountForHoliday).FontBold = False
        Next
        optHoliday(Index).FontBold = True
End Sub

Private Sub optHoliday_GotFocus(Index As Integer)
        mctopbannerTela.BannerDescription = optHoliday(Index).ToolTipText
End Sub

Private Sub optHoliday_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then mcroundbutton.SetFocus
        End If
End Sub

Private Sub SSTabEnvironment_Click(PreviousTab As Integer)
        Select Case SSTabEnvironment.Tab
               Case 0: cheEnvironment(0).SetFocus
               Case 1: cheValidation(0).SetFocus
        End Select
End Sub

