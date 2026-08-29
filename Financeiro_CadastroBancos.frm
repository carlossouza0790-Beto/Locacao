VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form FinanceiroBancos 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Bancos"
   ClientHeight    =   7740
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12285
   Icon            =   "Financeiro_CadastroBancos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7740
   ScaleWidth      =   12285
   Begin VB.PictureBox Picture2 
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   0
      ScaleHeight     =   255
      ScaleWidth      =   8055
      TabIndex        =   59
      Top             =   7440
      Width           =   8055
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Esc_Sair"
         Height          =   195
         Index           =   11
         Left            =   6660
         TabIndex        =   65
         ToolTipText     =   "Encerra a janela de lançamento."
         Top             =   0
         Width           =   630
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   9
         Left            =   5220
         Picture         =   "Financeiro_CadastroBancos.frx":000C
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
         TabIndex        =   64
         ToolTipText     =   "Limpa as campos para um novo lançamento."
         Top             =   0
         Width           =   660
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   0
         Left            =   4020
         Picture         =   "Financeiro_CadastroBancos.frx":62A2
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
         TabIndex        =   63
         ToolTipText     =   "Grava ou Altera um lançamento."
         Top             =   0
         Width           =   750
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   7
         Left            =   2820
         Picture         =   "Financeiro_CadastroBancos.frx":66E4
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
         TabIndex        =   62
         ToolTipText     =   "Exclui um Lançamento."
         Top             =   0
         Width           =   735
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   6
         Left            =   1380
         Picture         =   "Financeiro_CadastroBancos.frx":880E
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
         TabIndex        =   61
         ToolTipText     =   "Abre a janela de pesquisa."
         Top             =   0
         Width           =   915
      End
      Begin VB.Image ImageShotCut 
         Height          =   240
         Index           =   5
         Left            =   0
         Picture         =   "Financeiro_CadastroBancos.frx":9650
         Top             =   0
         Width           =   240
      End
      Begin VB.Label LabelShotCut 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "F4_Relatórios"
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   60
         ToolTipText     =   "Abre as opçõe de relatórios."
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6135
      Left            =   10560
      ScaleHeight     =   6135
      ScaleWidth      =   1695
      TabIndex        =   47
      Top             =   960
      Width           =   1695
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   48
         ToolTipText     =   "Relatórios"
         Top             =   1320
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
         Picture         =   "Financeiro_CadastroBancos.frx":F262
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   49
         ToolTipText     =   "Pesquisa"
         Top             =   2040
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
         Picture         =   "Financeiro_CadastroBancos.frx":10F6C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   50
         ToolTipText     =   "Exclusão de cliente."
         Top             =   2880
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
         Picture         =   "Financeiro_CadastroBancos.frx":11DBE
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   51
         ToolTipText     =   "Gravar ou Alterar um cliente."
         Top             =   3720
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
         Picture         =   "Financeiro_CadastroBancos.frx":120D8
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   52
         ToolTipText     =   "Incluir um novo cliente"
         Top             =   4560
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
         Picture         =   "Financeiro_CadastroBancos.frx":1252A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   53
         ToolTipText     =   "Sair do cadastro de cliente."
         Top             =   5400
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
         Picture         =   "Financeiro_CadastroBancos.frx":12E0C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   990
         TabIndex        =   54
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
         Picture         =   "Financeiro_CadastroBancos.frx":12F6B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   55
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
         Picture         =   "Financeiro_CadastroBancos.frx":13BBD
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   56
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
         Picture         =   "Financeiro_CadastroBancos.frx":1480F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   120
         TabIndex        =   57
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
         Picture         =   "Financeiro_CadastroBancos.frx":15461
         BackColor       =   14215660
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   960
      ScaleHeight     =   315
      ScaleWidth      =   795
      TabIndex        =   45
      Top             =   840
      Visible         =   0   'False
      Width           =   855
   End
   Begin TabDlg.SSTab sstBanco 
      Height          =   6135
      Left            =   0
      TabIndex        =   3
      Top             =   960
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10821
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   706
      BackColor       =   -2147483638
      ForeColor       =   8421376
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Bancos"
      TabPicture(0)   =   "Financeiro_CadastroBancos.frx":160B3
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameBanco(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Boleto"
      TabPicture(1)   =   "Financeiro_CadastroBancos.frx":160CF
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameBanco(1)"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Indicadores"
      TabPicture(2)   =   "Financeiro_CadastroBancos.frx":160EB
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameBanco(2)"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Parametros"
      TabPicture(3)   =   "Financeiro_CadastroBancos.frx":16107
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "FrameBanco(3)"
      Tab(3).ControlCount=   1
      Begin VB.Frame FrameBanco 
         Caption         =   "Parametros"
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
         Height          =   5535
         Index           =   3
         Left            =   -74880
         TabIndex        =   36
         Top             =   120
         Width           =   10215
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Controle de Cheque TB:"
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
            Height          =   735
            Index           =   20
            Left            =   840
            TabIndex        =   40
            Top             =   360
            Width           =   9015
            Begin VB.TextBox txtNroChequeTB 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7680
               MaxLength       =   10
               TabIndex        =   41
               Text            =   "00000000"
               Top             =   360
               Width           =   1215
            End
            Begin VB.Label LabelConfiguracoes 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Informe o número de cheque a iniciar o controle automático para TB:"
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
               Height          =   255
               Index           =   6
               Left            =   600
               TabIndex        =   42
               ToolTipText     =   "Loop para verificar datas existente no movimento..."
               Top             =   360
               Width           =   6975
            End
         End
         Begin VB.Frame fraConfiguracoes 
            Caption         =   "Controle de Cheque (Contas a Pagar):"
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
            Height          =   735
            Index           =   1
            Left            =   840
            TabIndex        =   37
            Top             =   1200
            Width           =   9015
            Begin VB.TextBox txtNroChequeCP 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7680
               MaxLength       =   10
               TabIndex        =   38
               Text            =   "00000000"
               Top             =   360
               Width           =   1215
            End
            Begin VB.Label LabelConfiguracoes 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "Informe o número de cheque a iniciar o controle automático para Contas a Pagar:"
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
               Height          =   255
               Index           =   1
               Left            =   360
               TabIndex        =   39
               ToolTipText     =   "Loop para verificar datas existente no movimento..."
               Top             =   360
               Width           =   7215
            End
         End
         Begin VB.Image ImageBanco 
            Height          =   480
            Index           =   3
            Left            =   120
            Picture         =   "Financeiro_CadastroBancos.frx":16123
            Top             =   360
            Width           =   480
         End
      End
      Begin VB.Frame FrameBanco 
         Caption         =   "Indicadores"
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
         Height          =   5535
         Index           =   2
         Left            =   -74880
         TabIndex        =   25
         Top             =   120
         Width           =   10215
         Begin SimpleCombo.Combo comIndicadorOcorrencia 
            Height          =   315
            Left            =   5565
            TabIndex        =   26
            Top             =   1680
            Width           =   4335
            _ExtentX        =   7646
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
         Begin SimpleCombo.Combo comPrimeiraInstrucao 
            Height          =   315
            Left            =   5565
            TabIndex        =   27
            Top             =   2040
            Width           =   4335
            _ExtentX        =   7646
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
         Begin SimpleCombo.Combo comEspecieTitulo 
            Height          =   315
            Left            =   5565
            TabIndex        =   28
            Top             =   2400
            Width           =   4335
            _ExtentX        =   7646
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
         Begin SimpleCombo.Combo comCarteira 
            Height          =   315
            Left            =   5565
            TabIndex        =   29
            Top             =   1320
            Width           =   4335
            _ExtentX        =   7646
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
         Begin SimpleCombo.Combo comMoeda 
            Height          =   315
            Left            =   5565
            TabIndex        =   30
            Top             =   960
            Width           =   4335
            _ExtentX        =   7646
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
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Código Indicador da Ocorrência:"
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
            Left            =   2580
            TabIndex        =   35
            Top             =   1680
            Width           =   2910
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Primeira Instrução de Cobrança:"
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
            Left            =   2625
            TabIndex        =   34
            Top             =   2040
            Width           =   2865
         End
         Begin VB.Image ImageBanco 
            Height          =   480
            Index           =   2
            Left            =   180
            Picture         =   "Financeiro_CadastroBancos.frx":1642D
            Top             =   390
            Width           =   480
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Espécie do Título:"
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
            Left            =   3870
            TabIndex        =   33
            Top             =   2400
            Width           =   1620
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Código Indicador do tipo de Carteira:"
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
            Index           =   19
            Left            =   2205
            TabIndex        =   32
            Top             =   1320
            Width           =   3285
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Código Indicador do Tipo de Moeda (Moeda):"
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
            Index           =   22
            Left            =   1365
            TabIndex        =   31
            Top             =   960
            Width           =   4125
         End
      End
      Begin VB.Frame FrameBanco 
         Caption         =   "Boleto"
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
         Height          =   5535
         Index           =   1
         Left            =   -74880
         TabIndex        =   10
         Top             =   120
         Width           =   10215
         Begin VB.TextBox txtOutrosAcrescimos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   43
            Top             =   2520
            Width           =   1575
         End
         Begin VB.TextBox txtInstrucoesCaixa 
            BackColor       =   &H00FFFFFF&
            Height          =   2475
            Left            =   2880
            MaxLength       =   500
            MultiLine       =   -1  'True
            TabIndex        =   17
            ToolTipText     =   "Caixa de texto para instruções ao caixa.  Para mover-se para a próxima linha CTRL + Enter."
            Top             =   2880
            Width           =   7215
         End
         Begin VB.TextBox txtLocalPagamento 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   50
            TabIndex        =   16
            Top             =   360
            Width           =   3855
         End
         Begin VB.TextBox txtEspecieDocumento 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   15
            Top             =   720
            Width           =   1575
         End
         Begin VB.TextBox txtAceite 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   14
            Top             =   1080
            Width           =   1575
         End
         Begin VB.TextBox txtNumeroBancarioInicial 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   13
            Top             =   1440
            Width           =   1575
         End
         Begin VB.TextBox txtNumeroBancarioFinal 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   12
            Top             =   1800
            Width           =   1575
         End
         Begin VB.TextBox txtValorJurosMora 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   2880
            MaxLength       =   10
            TabIndex        =   11
            Top             =   2160
            Width           =   1575
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Outros Acrescimos:"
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
            Left            =   1020
            TabIndex        =   44
            Top             =   2520
            Width           =   1740
         End
         Begin VB.Image ImageBanco 
            Height          =   480
            Index           =   1
            Left            =   60
            Picture         =   "Financeiro_CadastroBancos.frx":16737
            Top             =   390
            Width           =   480
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Instruções ao Caixa:"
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
            Index           =   26
            Left            =   960
            TabIndex        =   24
            Top             =   2880
            Width           =   1800
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Local de Pagamento:"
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
            Index           =   18
            Left            =   840
            TabIndex        =   23
            Top             =   360
            Width           =   1920
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Espécie Documento:"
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
            Left            =   885
            TabIndex        =   22
            Top             =   720
            Width           =   1875
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Aceite:"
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
            Left            =   2145
            TabIndex        =   21
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Número Bancário:(Inicial):"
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
            Left            =   465
            TabIndex        =   20
            Top             =   1440
            Width           =   2295
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Número Bancário:(Final):"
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
            Left            =   540
            TabIndex        =   19
            Top             =   1800
            Width           =   2220
         End
         Begin VB.Label LabelAgencias 
            AutoSize        =   -1  'True
            Caption         =   "Valor do Juros de Mora:"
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
            Left            =   615
            TabIndex        =   18
            Top             =   2160
            Width           =   2145
         End
      End
      Begin VB.Frame FrameBanco 
         Caption         =   "Bancos"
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
         Height          =   5535
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   10215
         Begin MSComctlLib.ListView ListViewBanco 
            Height          =   4215
            Left            =   3000
            TabIndex        =   9
            Top             =   1200
            Width           =   7095
            _ExtentX        =   12515
            _ExtentY        =   7435
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            HotTracking     =   -1  'True
            HoverSelection  =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   16777215
            BorderStyle     =   1
            Appearance      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   0
         End
         Begin VB.TextBox txtAutomatico 
            BackColor       =   &H000000C0&
            Height          =   315
            Left            =   120
            MaxLength       =   5
            TabIndex        =   8
            Top             =   1440
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.CommandButton butTabelas 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   1
            Left            =   6720
            Picture         =   "Financeiro_CadastroBancos.frx":16B79
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   840
            Width           =   375
         End
         Begin VB.TextBox txtNumero 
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
            Height          =   315
            Left            =   3000
            MaxLength       =   5
            TabIndex        =   0
            Top             =   480
            Width           =   1935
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
            Height          =   300
            Left            =   3000
            MaxLength       =   30
            TabIndex        =   1
            Top             =   840
            Width           =   3735
         End
         Begin VB.TextBox txtIDBanco 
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
            MaxLength       =   10
            TabIndex        =   2
            ToolTipText     =   "Código de controle interno do sistema (Chave ID)"
            Top             =   960
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Número do Banco:"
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
            Index           =   1
            Left            =   930
            TabIndex        =   6
            Top             =   480
            Width           =   1935
         End
         Begin VB.Image ImageBanco 
            Height          =   480
            Index           =   0
            Left            =   120
            Picture         =   "Financeiro_CadastroBancos.frx":16C63
            Top             =   360
            Width           =   480
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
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
            Index           =   0
            Left            =   1350
            TabIndex        =   5
            Top             =   840
            Width           =   1515
         End
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   58
      Top             =   0
      Width           =   12285
      _ExtentX        =   21669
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
      Picture         =   "Financeiro_CadastroBancos.frx":1752D
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   10680
      TabIndex        =   46
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7320
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Financeiro_CadastroBancos.frx":17549
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   12480
      X2              =   0
      Y1              =   7200
      Y2              =   7200
   End
End
Attribute VB_Name = "FinanceiroBancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstBanco As New ADODB.Recordset
Dim SqlViewBanco As String

Dim LiBancoID As ListItem
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstBanco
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

Private Sub SCloseAbas(argFlag As Boolean)
        With sstBanco
            .TabEnabled(1) = argFlag
            .TabEnabled(2) = argFlag
            .TabEnabled(3) = argFlag
        End With
        
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SCombos()
'        S_Message "Carregando combo carteira..."
'                  If Not FlagCarteira Then Exit Sub
'
'                  With rstCarteira
'                         If .RecordCount > 0 Then
'                            .MoveLast
'                            .MoveFirst
'                            comCarteira.DataArray = .GetRows(.RecordCount)
'                         Else
'                            comCarteira.DataArray = Empty
'                         End If
'                         comCarteira.Enabled = .RecordCount > 0
'                         .Close
'                         Set rstCarteira = Nothing
'                  End With
'
'        S_Message "Carregando combo moeda..."
'                  If Not FlagMoeda Then Exit Sub
'
'                  With rstMoeda
'                        If .RecordCount > 0 Then
'                           .MoveLast
'                           .MoveFirst
'                           comMoeda.DataArray = .GetRows(.RecordCount)
'                        Else
'                           comMoeda.DataArray = Empty
'                        End If
'                        comMoeda.Enabled = .RecordCount > 0
'                        .Close
'                        Set rstMoeda = Nothing
'                  End With
'
'        S_Message "Carregando combo Indicador de Ocorrência..."
'                  If Not FlagIndicadorOcorrencia Then Exit Sub
'
'                  With rstIndicadorOcorrencia
'                        If .RecordCount > 0 Then
'                           .MoveLast
'                           .MoveFirst
'                           comIndicadorOcorrencia.DataArray = .GetRows(.RecordCount)
'                        Else
'                           comIndicadorOcorrencia.DataArray = Empty
'                        End If
'                        comIndicadorOcorrencia.Enabled = .RecordCount > 0
'                        .Close
'                        Set rstIndicadorOcorrencia = Nothing
'                  End With
'
'        S_Message "Carregando combo Primeira Instrução..."
'                  If Not FlagPrimeiraInstrucao Then Exit Sub
'
'                  With rstPrimeiraInstrucao
'                        If .RecordCount > 0 Then
'                           .MoveLast
'                           .MoveFirst
'                           comPrimeiraInstrucao.DataArray = .GetRows(.RecordCount)
'                        Else
'                           comPrimeiraInstrucao.DataArray = Empty
'                        End If
'                        comPrimeiraInstrucao.Enabled = .RecordCount > 0
'                        .Close
'                        Set rstPrimeiraInstrucao = Nothing
'                  End With
'
'        S_Message "Carregando combo Espécie do Título..."
'                  If Not FlagEspecieTitulo Then Exit Sub
'
'                  With rstEspecieTitulo
'                        If .RecordCount > 0 Then
'                           .MoveLast
'                           .MoveFirst
'                           comEspecieTitulo.DataArray = .GetRows(.RecordCount)
'                        Else
'                           comEspecieTitulo.DataArray = Empty
'                        End If
'                        comEspecieTitulo.Enabled = .RecordCount > 0
'                        .Close
'                        Set rstEspecieTitulo = Nothing
'                  End With

        S_EndOFMessage
End Sub

Private Sub SListViewBanco()
        Dim i As Integer

        S_Message "Cria o cabecalho..."
                        With ListViewBanco
                                ListViewBanco.ColumnHeaders.Clear
                                ListViewBanco.ListItems.Clear
                                ListViewBanco.ColumnHeaders.Add , , "Código", 923
                                ListViewBanco.ColumnHeaders.Add , , "Número", 1000, lvwColumnLeft
                                ListViewBanco.ColumnHeaders.Add , , "Nome", 3500, lvwColumnLeft
                        End With

        With rstBanco
                If rstBanco.RecordCount = 0 Then Exit Sub

                S_Message "Carga de registro..."
                                If .RecordCount > 0 Then .MoveFirst
                                Do While Not rstBanco.EOF
                                            Set LiBancoID = ListViewBanco.ListItems.Add(, "COD" & Str(!ID_Bancos), !ID_Bancos)
                                            LiBancoID.SubItems(1) = !numero
                                            LiBancoID.SubItems(2) = IIf(IsNull(!Nome), vbNullString, !Nome)

                                            .MoveNext
                                Loop
        End With

        S_ListViewColor Me, ListViewBanco, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
       If F_NavigateRegister(rstBanco, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstBanco, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstBanco, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstBanco, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToReport()
          ReDim pToReportOption(0 To 1, 0 To 1)
          pToReportOption(0, 0) = "Bancos": pToReportOption(0, 1) = 1
          S_Reports "Lis_Bancos", "Cadastro_Bancos", cOpcaoInDireta, IIf(Trim(txtIDBanco.Text) = vbNullString, 0, txtIDBanco.Text)
End Sub

Private Sub SToSearch()
          With ToolsSensitiveSearch
             .PassVarWhoParameters = "Cadastro_Bancos|ID_Bancos/Nome|ID_Bancos/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
     
        On Error GoTo errGoSToExclude

        If Trim(txtIDBanco.Text) = vbNullString Then
           S_ErroBox "Sem Banco ativo...", _
                     "Para poder excluir é necessário que o Banco esteja ativa em tela.", _
                     "Exclusão cancelada..."

           S_EndOFMessage
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir este Banco ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

        S_Message "Excluindo registro..."
                        If F_ExcludeRegister("Cadastro_Bancos", txtIDBanco.Text, "Bancos") Then
                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                        Else
                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                        End If
                        SToNew
                        SListViewBanco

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

Private Sub SToSave()
        On Error GoTo errGoSToSave

        S_Message "Consistindo  dados para gravação..."
                        If Not FBanco("Numero", 0) Then Exit Sub
                        If Not FBanco("Nome", 0) Then Exit Sub

        S_Message "Gravando..."
                        With rstBanco
                               If Trim(txtIDBanco.Text) = vbNullString Then
                                  .AddNew
                               Else
                                    .Find "ID_Bancos=" & txtIDBanco.Text, , adSearchBackward
                                    If Not rstBanco.EOF Then
                                       If MsgBox("Banco já existe. Deseja altera-lo ?", _
                                          vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                          "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                      Else
                                          .AddNew
                                      End If
                                End If

                                !numero = IIf(Trim(txtNumero.Text) = vbNullString, Null, txtNumero.Text)
                                !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)

                                !LocalPagamento = IIf(Trim(txtLocalPagamento.Text) = vbNullString, Null, txtLocalPagamento.Text)
                                !EspecieDocumento = IIf(Trim(txtEspecieDocumento.Text) = vbNullString, Null, txtEspecieDocumento.Text)
                                !Aceite = IIf(Trim(txtAceite.Text) = vbNullString, Null, txtAceite.Text)
                                !ID_Carteira = comCarteira.ID
                                !ID_EspecieMoeda = comMoeda.ID
                                !NumeroBancarioInicial = IIf(Trim(txtNumeroBancarioInicial.Text) = vbNullString, Null, txtNumeroBancarioInicial.Text)
                                !NumeroBancarioFinal = IIf(Trim(txtNumeroBancarioFinal.Text) = vbNullString, Null, txtNumeroBancarioFinal.Text)
                                !ValorJurosMora = CDbl(IIf(Trim(txtValorJurosMora.Text) = vbNullString, 0, txtValorJurosMora.Text))
                                !OutrosAcrescimos = CDbl(IIf(Trim(txtOutrosAcrescimos.Text) = vbNullString, 0, txtOutrosAcrescimos.Text))
                                !InstrucaoCaixa = IIf(Trim(txtInstrucoesCaixa.Text) = vbNullString, Null, txtInstrucoesCaixa.Text)

                                !ID_IndicadorOcorrencia = comIndicadorOcorrencia.ID
                                !ID_PrimeiraInstrucao = comPrimeiraInstrucao.ID
                                !ID_EspecieTitulo = comEspecieTitulo.ID

                                If IsNull(!DataCadastro) Then !DataCadastro = Date
                                .Update

'                                If IniPositioningFirstRegister Then
'                                   If .RecordCount > 0 Then .MoveFirst: SToLoad
'                                ElseIf IniPositioningLastRegister Then
'                                       If .RecordCount > 0 Then .MoveLast: SToLoad
'                                Else
'                                   SToNew
'                                End If
                        End With


        SListViewBanco

GoSToSave:
        sstBanco.Tab = 0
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
     
        On Error GoTo errGoSToNew

        S_Message "Limpando campos para novas entradas..."
                  For Each Controles In Me.Controls
                       If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                       If TypeOf Controles Is Combo Then Controles.ID = 0
                  Next
                  S_LockButton Me, False
                  txtNumero.SetFocus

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
        '  On Error GoTo errGoSToLoad

        SToNew

        With rstBanco
                If .BOF Then GoTo GoSToLoad
                If .EOF Then GoTo GoSToLoad

                S_Message "Carregando do informação do banco de dados..."
                                txtIDBanco.Text = !ID_Bancos
                                If Not IsNull(!numero) Then txtNumero.Text = rstBanco!numero
                                If Not IsNull(!Nome) Then txtNome.Text = rstBanco!Nome

                                If Not IsNull(!LocalPagamento) Then txtLocalPagamento.Text = !LocalPagamento
                                If Not IsNull(!EspecieDocumento) Then txtEspecieDocumento.Text = !EspecieDocumento
                                If Not IsNull(!Aceite) Then txtAceite.Text = !Aceite
                                If Not IsNull(!ID_Carteira) Then comCarteira.ID = !ID_Carteira
                                If Not IsNull(!ID_EspecieMoeda) Then comMoeda.ID = !ID_EspecieMoeda
                                If Not IsNull(!NumeroBancarioInicial) Then txtNumeroBancarioInicial.Text = !NumeroBancarioInicial
                                If Not IsNull(!NumeroBancarioFinal) Then txtNumeroBancarioFinal.Text = !NumeroBancarioFinal
                                If Not IsNull(!ValorJurosMora) Then txtValorJurosMora.Text = !ValorJurosMora
                                If Not IsNull(!OutrosAcrescimos) Then txtOutrosAcrescimos.Text = !OutrosAcrescimos
                                If Not IsNull(!InstrucaoCaixa) Then txtInstrucoesCaixa.Text = !InstrucaoCaixa
                                If Not IsNull(!ID_IndicadorOcorrencia) Then comIndicadorOcorrencia.ID = !ID_IndicadorOcorrencia
                                If Not IsNull(!ID_PrimeiraInstrucao) Then comPrimeiraInstrucao.ID = !ID_PrimeiraInstrucao
                                If Not IsNull(!ID_EspecieTitulo) Then comEspecieTitulo.ID = !ID_EspecieTitulo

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

Private Function FBanco(Campo As String, Aba As Integer)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistência dos dados..."
        sstBanco.Tab = Aba
        Select Case Campo
               Case "Inicial"
                    If Trim(txtNumeroBancarioInicial.Text) = vbNullString Then
                       S_ErroBox "Campo Vazio...", _
                                 "O Número Bancário Inicial está vazio.  Seu preechimento é obrigatório.", _
                                 "Validação de Campo"
                       Flag = False
                    End If
               Case "Final"
                    If Trim(txtNumeroBancarioFinal.Text) = vbNullString Then
                       S_ErroBox "Campo Vazio...", _
                                 "O Número Bancário Final está vazio.  Seu preechimento é obrigatório.", _
                                 "Validação de Campo"
                       Flag = False
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                       S_ErroBox "Campo Vazio...", _
                                 "O Campo Nome está vazio.  Seu preechimento é obrigatório.", _
                                 "Validação de Campo"
                       Flag = False
                    End If
               Case "Numero"
                    If Trim(txtNumero.Text) = vbNullString Then
                       S_ErroBox "Campo Vazio...", _
                                 "O Campo Número está vazio.  Seu preechimento é obrigatório.", _
                                 "Validação de Campo"
                       Flag = False
                    ElseIf Not IsNumeric(F_OnlyNumbers(txtNumero.Text)) Then
                           S_ErroBox "Tipo invalido...", _
                                     "Este campo é composto somente de NUMEROS.  Portanto informe somente números.", _
                                     "Validação de Campos"
                           Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Campo
                  Case "Inicial": txtNumeroBancarioInicial.SetFocus
                  Case "Final": txtNumeroBancarioFinal.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Numero": txtNumero.SetFocus
           End Select
        End If
        FBanco = Flag

        S_EndOFMessage
End Function

Private Sub comCarteira_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comCarteira_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comIndicadorOcorrencia.SetFocus
End Sub

Private Sub comEspecieTitulo_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comEspecieTitulo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           sstBanco.Tab = sstBanco.Tab + 1
           txtNroChequeTB.SetFocus
        End If
End Sub

Private Sub comIndicadorOcorrencia_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comIndicadorOcorrencia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comPrimeiraInstrucao.SetFocus
End Sub

Private Sub comMoeda_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comMoeda_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comCarteira.SetFocus
End Sub

Private Sub comPrimeiraInstrucao_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub comPrimeiraInstrucao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comEspecieTitulo.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: SToSearch
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8: SToNew
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl
                       If Trim(txtIDBanco.Text) <> vbNullString Then
                           sstBanco.Tab = Choose(sstBanco.Tab + 1, 1, 2, 3, 0)
                       End If
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If
        
        S_Message "Acionando Janela de Empresas..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Cadastro de Bancos.", "Bancos.", True, True
                  Show
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Bancos") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewBanco = "Select * From Cadastro_Bancos " & _
                                     "Where Cadastro_Bancos.FlagExclusao=False " & _
                                     "order By Cadastro_Bancos.Numero"

        S_Message "Abrindo a tabela de Bancos..."
                  Set rstBanco = CreateObject("ADODB.RecordSet")
                  Set rstBanco.ActiveConnection = CnnConexao
                  rstBanco.Open SqlViewBanco, , adOpenKeyset, adCmdTable
                  
        sstBanco.Tab = 0
        S_LockButton Me, False
        SCloseAbas False

        S_Message "Combos"
                  SCombos

        S_Message "Configurando grade de informação..."
                  SListViewBanco

        S_Message "Configurando grade de informação..."
                  SListViewBanco
                  
        S_Message "Posicionando registros."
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

        rstBanco.Close
        Set rstBanco = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewBanco_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewBanco, ColumnHeader.Index - 1
End Sub

Private Sub ListViewBanco_DblClick()
        Dim Criterio As String

        Let Criterio = "ID_Bancos=" & Trim(Mid$((ListViewBanco.SelectedItem.Key), 4, Len(ListViewBanco.SelectedItem.Key) - 3))

        With rstBanco
              .Find Criterio, , adSearchBackward
               If Not rstBanco.EOF Then SToLoad
        End With
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
            Select Case Index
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

Private Sub sstBanco_Click(PreviousTab As Integer)
          Select Case sstBanco.Tab
                   Case 0
                        mctopbannerTela.BannerCaption = "Cadastro de Bancos"
                        txtNumero.SetFocus
                   Case 1
                        mctopbannerTela.BannerCaption = "Dados para o Boleto"
                        txtLocalPagamento.SetFocus
                   Case 2
                        mctopbannerTela.BannerCaption = "Indicadores do Boleto"
                        comMoeda.SetFocus
                   Case 3
                        mctopbannerTela.BannerCaption = "Parametros bancário"
                        txtNroChequeTB.SetFocus
          End Select
End Sub

Private Sub txtAceite_Change()
        S_LockButton Me, True
End Sub

Private Sub txtAceite_GotFocus()
        txtAceite.SelLength = txtAceite.MaxLength
        txtAceite.BackColor = IniColorGoFocus
End Sub

Private Sub txtAceite_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumeroBancarioInicial.SetFocus
End Sub

Private Sub txtAceite_LostFocus()
        txtAceite.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstBanco
                  .MoveFirst
                  .Find "ID_Bancos=" & txtAutomatico.Text, , adSearchBackward
                  If Not .EOF Then SToLoad
           End With
        End If
End Sub

Private Sub txtEspecieDocumento_Change()
        S_LockButton Me, True
End Sub

Private Sub txtEspecieDocumento_GotFocus()
        txtEspecieDocumento.SelLength = txtEspecieDocumento.MaxLength
        txtEspecieDocumento.BackColor = IniColorGoFocus
End Sub

Private Sub txtEspecieDocumento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAceite.SetFocus
End Sub

Private Sub txtEspecieDocumento_LostFocus()
        txtEspecieDocumento.BackColor = IniColorLostFocus
End Sub

Private Sub txtFormulario_Change()
        S_LockButton Me, True
End Sub


Private Sub txtInstrucoesCaixa_Change()
        S_LockButton Me, True
End Sub

Private Sub txtInstrucoesCaixa_GotFocus()
        txtInstrucoesCaixa.SelLength = txtInstrucoesCaixa.MaxLength
        txtInstrucoesCaixa.BackColor = IniColorGoFocus
End Sub

Private Sub txtInstrucoesCaixa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           sstBanco.Tab = sstBanco.Tab + 1
           comMoeda.SetFocus
        End If
End Sub

Private Sub txtInstrucoesCaixa_LostFocus()
        txtInstrucoesCaixa.BackColor = IniColorLostFocus
End Sub

Private Sub txtLocalPagamento_Change()
        S_LockButton Me, True
End Sub

Private Sub txtLocalPagamento_GotFocus()
        txtLocalPagamento.SelLength = txtLocalPagamento.MaxLength
        txtLocalPagamento.BackColor = IniColorGoFocus
End Sub

Private Sub txtLocalPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEspecieDocumento.SetFocus
End Sub

Private Sub txtLocalPagamento_LostFocus()
        txtLocalPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        S_LockButton Me, True
        Me.Caption = VersaoWin & txtNumero.Text & " - " & txtNome.Text
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub txtNroChequeCP_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNroChequeCP_GotFocus()
        txtNroChequeCP.SelLength = txtNroChequeCP.MaxLength
        txtNroChequeCP.BackColor = IniColorGoFocus
End Sub

Private Sub txtNroChequeCP_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub txtNroChequeCP_LostFocus()
        txtNroChequeCP.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroChequeTB_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNroChequeTB_GotFocus()
        txtNroChequeTB.SelLength = txtNroChequeTB.MaxLength
        txtNroChequeTB.BackColor = IniColorGoFocus
End Sub

Private Sub txtNroChequeTB_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroChequeCP.SetFocus
End Sub

Private Sub txtNroChequeTB_LostFocus()
        txtNroChequeTB.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumero_Change()
        S_LockButton Me, True

        sstBanco.TabEnabled(1) = Len(txtNumero.Text) > 0
        sstBanco.TabEnabled(2) = Len(txtNumero.Text) > 0
        sstBanco.TabEnabled(3) = Len(txtNumero.Text) > 0
        'sstBanco.TabEnabled(4) = Len(txtNumero.Text) > 0
End Sub

Private Sub txtNumero_GotFocus()
        txtNumero.SelLength = txtNumero.MaxLength
        txtNumero.BackColor = IniColorGoFocus
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBanco("Numero", 0) Then
             S_Message "Ativando auto busca pela Descrição do Banco..."
                           With rstBanco
                                If .RecordCount > 0 Then .MoveFirst
                                .Find "Numero=" & txtNumero.Text
                                If Not .EOF Then SToLoad
                           End With
                S_EndOFMessage
            End If
            txtNome.SetFocus
         End If
End Sub

Private Sub txtNumero_LostFocus()
        txtNumero.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumeroBancarioFinal_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNumeroBancarioFinal_GotFocus()
        txtNumeroBancarioFinal.SelLength = txtNumeroBancarioFinal.MaxLength
        txtNumeroBancarioFinal.BackColor = IniColorGoFocus
End Sub

Private Sub txtNumeroBancarioFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBanco("Final", sstBanco.Tab) Then txtValorJurosMora.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNumeroBancarioFinal_LostFocus()
        txtNumeroBancarioFinal.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumeroBancarioInicial_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNumeroBancarioInicial_GotFocus()
        txtNumeroBancarioInicial.SelLength = txtNumeroBancarioInicial.MaxLength
        txtNumeroBancarioInicial.BackColor = IniColorGoFocus
End Sub

Private Sub txtNumeroBancarioInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBanco("Inicial", sstBanco.Tab) Then txtNumeroBancarioFinal.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNumeroBancarioInicial_LostFocus()
        txtNumeroBancarioInicial.BackColor = IniColorLostFocus
End Sub

Private Sub txtOutrosAcrescimos_Change()
        S_LockButton Me, True
End Sub

Private Sub txtOutrosAcrescimos_GotFocus()
        txtOutrosAcrescimos.SelLength = txtInstrucoesCaixa.MaxLength
        txtOutrosAcrescimos.BackColor = IniColorGoFocus
End Sub

Private Sub txtOutrosAcrescimos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtInstrucoesCaixa.SetFocus
End Sub

Private Sub txtValorJurosMora_Change()
        S_LockButton Me, True
End Sub

Private Sub txtValorJurosMora_GotFocus()
        txtValorJurosMora.SelLength = txtValorJurosMora.MaxLength
        txtValorJurosMora.BackColor = IniColorGoFocus
End Sub

Private Sub txtValorJurosMora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtOutrosAcrescimos.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorJurosMora_LostFocus()
        txtValorJurosMora.BackColor = IniColorLostFocus
End Sub
