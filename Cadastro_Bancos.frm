VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form CadastroBancos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Bancos"
   ClientHeight    =   8205
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12810
   Icon            =   "Cadastro_Bancos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8205
   ScaleWidth      =   12810
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11400
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   47
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   48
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
         Picture         =   "Cadastro_Bancos.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   49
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
         Picture         =   "Cadastro_Bancos.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   50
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
         Picture         =   "Cadastro_Bancos.frx":107B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   51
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
         Picture         =   "Cadastro_Bancos.frx":1278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   52
         ToolTipText     =   "Exclusão do Banco"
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
         Picture         =   "Cadastro_Bancos.frx":1481
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   53
         ToolTipText     =   "Gravar ou Alterar um Banco"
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
         Picture         =   "Cadastro_Bancos.frx":1668
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   54
         ToolTipText     =   "Incluir um novo Banco"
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
         Picture         =   "Cadastro_Bancos.frx":17F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   55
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
         Picture         =   "Cadastro_Bancos.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   56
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
         Picture         =   "Cadastro_Bancos.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   57
         ToolTipText     =   "Sair do cadastro de Bancos"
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
         Picture         =   "Cadastro_Bancos.frx":1D73
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameBanco 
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
      Height          =   7635
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   11295
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   600
         TabIndex        =   58
         Top             =   840
         Width           =   9495
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            Caption         =   "Configuração do Boleto"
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
            Height          =   315
            Left            =   0
            TabIndex        =   59
            Top             =   120
            Width           =   9375
         End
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
         Left            =   -240
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   42
         ToolTipText     =   "Código de controle interno do sistema (Chave ID)"
         Top             =   720
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.TextBox txtAutomatico 
         BackColor       =   &H000000C0&
         Height          =   315
         Left            =   -240
         MaxLength       =   5
         TabIndex        =   41
         Top             =   360
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtDigitoAgencia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   7560
         MaxLength       =   5
         TabIndex        =   39
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtDataLimite 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   38
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtDigito 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   9600
         MaxLength       =   5
         TabIndex        =   36
         Top             =   480
         Width           =   375
      End
      Begin VB.TextBox txtLocalPagamento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   34
         Top             =   3840
         Width           =   9375
      End
      Begin VB.TextBox txtJurosDiarios 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   5640
         MaxLength       =   20
         TabIndex        =   32
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtSequenciaArquivoRemessa 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   8040
         MaxLength       =   20
         TabIndex        =   30
         Top             =   1680
         Width           =   1935
      End
      Begin VB.CommandButton ButtonCommPath 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Height          =   300
         Index           =   1
         Left            =   9600
         MaskColor       =   &H0000C0C0&
         Picture         =   "Cadastro_Bancos.frx":1F67
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   7200
         Width           =   375
      End
      Begin VB.CommandButton ButtonCommPath 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Height          =   300
         Index           =   0
         Left            =   9600
         MaskColor       =   &H0000C0C0&
         Picture         =   "Cadastro_Bancos.frx":2016
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   6600
         Width           =   375
      End
      Begin VB.TextBox txtPathRemessaRetorno 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   25
         Top             =   7200
         Width           =   9375
      End
      Begin VB.TextBox txtPathArquivoRemessa 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   24
         Top             =   6600
         Width           =   9375
      End
      Begin VB.TextBox txtInformacaoCaixa3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   22
         Top             =   5400
         Width           =   9375
      End
      Begin VB.TextBox txtInformacaoCaixa2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   21
         Top             =   4920
         Width           =   9375
      End
      Begin VB.TextBox txtInformacaoCaixa1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   80
         TabIndex        =   20
         Top             =   4440
         Width           =   9375
      End
      Begin VB.TextBox txtCarteira 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3120
         MaxLength       =   6
         TabIndex        =   19
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtDiasProtesto 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   5
         TabIndex        =   16
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtMulta 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   8040
         MaxLength       =   20
         TabIndex        =   14
         Top             =   2400
         Width           =   1935
      End
      Begin VB.TextBox txtInicioNossoNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3120
         MaxLength       =   20
         TabIndex        =   11
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtCodigoCedente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1680
         Width           =   1935
      End
      Begin VB.TextBox txtAgencia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   5760
         MaxLength       =   6
         TabIndex        =   6
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txtContaCorrente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   8040
         MaxLength       =   15
         TabIndex        =   5
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1560
         MaxLength       =   30
         TabIndex        =   2
         Top             =   480
         Width           =   3975
      End
      Begin VB.TextBox txtNumero 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   600
         MaxLength       =   5
         TabIndex        =   1
         Top             =   480
         Width           =   735
      End
      Begin SimpleCombo.Combo CmbCodigoProtesto 
         Height          =   315
         Left            =   5640
         TabIndex        =   43
         ToolTipText     =   "Codigo para Protesto"
         Top             =   3120
         Width           =   4365
         _ExtentX        =   7699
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
      Begin SimpleCombo.Combo CmbLayoutRemessa 
         Height          =   315
         Left            =   600
         TabIndex        =   46
         ToolTipText     =   "Layout da Remessa"
         Top             =   3120
         Width           =   4485
         _ExtentX        =   7911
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
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         Caption         =   "Informações para a troca de arquivos com o banco"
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
         Height          =   315
         Left            =   600
         TabIndex        =   60
         Top             =   6000
         Width           =   9375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Layout Remessa"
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
         Left            =   600
         TabIndex        =   45
         Top             =   2880
         Width           =   1605
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo para Protesto"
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
         Left            =   5640
         TabIndex        =   44
         Top             =   2880
         Width           =   2085
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Dig."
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
         Left            =   7560
         TabIndex        =   40
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Dig."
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
         Left            =   9600
         TabIndex        =   37
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Local de Pagamento"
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
         Left            =   600
         TabIndex        =   35
         Top             =   3600
         Width           =   1995
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Juros Diários (%)"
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
         Left            =   5640
         TabIndex        =   33
         Top             =   2160
         Width           =   1680
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Convênio"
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
         Index           =   11
         Left            =   8040
         TabIndex        =   31
         Top             =   1440
         Width           =   900
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Retorno"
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
         Left            =   600
         TabIndex        =   27
         Top             =   6960
         Width           =   765
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Remessa"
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
         Index           =   13
         Left            =   600
         TabIndex        =   26
         Top             =   6360
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Informações ao Caixa (será impresso em todos os boletos emitidos por esta conta)"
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
         Index           =   12
         Left            =   600
         TabIndex        =   23
         Top             =   4200
         Width           =   8250
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Carteira"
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
         Left            =   3120
         TabIndex        =   18
         Top             =   2160
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias para protesto"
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
         Index           =   9
         Left            =   600
         TabIndex        =   17
         Top             =   2160
         Width           =   1830
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Multa (%)"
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
         Index           =   8
         Left            =   8040
         TabIndex        =   15
         Top             =   2160
         Width           =   990
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Data Limite (em dias)"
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
         Left            =   5640
         TabIndex        =   13
         Top             =   1440
         Width           =   2115
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Inicio Nosso Numero"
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
         Left            =   3120
         TabIndex        =   12
         Top             =   1440
         Width           =   1995
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo Cedente"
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
         Left            =   600
         TabIndex        =   10
         Top             =   1440
         Width           =   1560
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Agência"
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
         Left            =   5760
         TabIndex        =   8
         Top             =   240
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Conta Corrente"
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
         Left            =   8040
         TabIndex        =   7
         Top             =   240
         Width           =   1515
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do Banco"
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
         Left            =   1560
         TabIndex        =   4
         Top             =   240
         Width           =   1530
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Número"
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
         Left            =   570
         TabIndex        =   3
         Top             =   240
         Width           =   735
      End
   End
   Begin MSComDlg.CommonDialog CommonDialogConfig 
      Left            =   9240
      Top             =   7560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   " "
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10800
      TabIndex        =   61
      Top             =   7560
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
      Picture         =   "Cadastro_Bancos.frx":20C5
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Cadastro_Bancos.frx":22AE
      Top             =   7680
      Width           =   5700
   End
End
Attribute VB_Name = "CadastroBancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstBanco As New ADODB.Recordset
Dim FlagBanco As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim CountControl As Integer
Dim VersaoWin As String

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "BANC_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "BANC_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "BANC_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "BANC_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "BANC_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "BANC_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "BANC_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "BANC_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "BANC_NEW")

End Function

Private Sub LockButton(argFlag)
        mcroundbuttonMenu(6).Enabled = argFlag
        mcroundbuttonMenu(7).Enabled = argFlag
        S_Senha
End Sub

Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstBanco.Close
          Set rstBanco = CreateObject("ADODB.RecordSet")
          Set rstBanco.ActiveConnection = CnnConexao
          rstBanco.Open argView, , adOpenKeyset, adCmdTable
End Sub
Private Sub SCombos()
                  
                  Dim rstCombo As New ADODB.Recordset
                  Dim cmdCombo As New ADODB.Command
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SP_ReturnLayoutRemessa"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveFirst
                          CmbLayoutRemessa.DataArray = .GetRows(.RecordCount)
                          CmbLayoutRemessa.id = 0
                       End If
                       .Close
                       Set cmdCombo = Nothing
                       Set rstCombo = Nothing
                  End With
                  
                  Set cmdCombo.ActiveConnection = CnnConexao
                      cmdCombo.CommandText = "SP_ReturnCodigoProtesto"
                  Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
                  With rstCombo
                       If .RecordCount > 0 Then
                          .MoveFirst
                          CmbCodigoProtesto.DataArray = .GetRows(.RecordCount)
                          CmbCodigoProtesto.id = 0
                       End If
                       .Close
                       Set cmdCombo = Nothing
                       Set rstCombo = Nothing
                  End With
                  
                  
        S_EndOFMessage
End Sub
Private Sub SToExit()
          Unload CadastroBancos
End Sub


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
Private Sub SToFirstRegister()
        If F_NavigateRegister(rstBanco, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstBanco, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstBanco, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstBanco, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        S_EndOFMessage
End Sub
Private Sub SToReport()
        S_Reports "rptBancos.rpt", "Cadastro_Bancos", cOpcaoDireta, IIf(Trim(txtIDBanco.Text) = vbNullString, 0, txtIDBanco.Text)
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo GoSToExclude

        If Trim(txtIDBanco.Text) = vbNullString Then
           S_ErroBox "Sem Banco ativo...", _
                     "Para poder excluir é necessário que o Banco esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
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
                        SOpenTable SqlView, True
                        SToNew
                    
GoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave()
        
        On Error GoTo errGoSToSave
  
        Dim Inclusao As Boolean
  
        S_Message "Consistindo  dados para gravação..."
                        If Not FBanco("Numero") Then Exit Sub
                        If Not FBanco("Nome") Then Exit Sub
                    
        S_Message "Gravando..."
                        With rstBanco
                               If Trim(txtIDBanco.Text) = vbNullString Then
                                  .AddNew
                                  Inclusao = True
                               Else
                                     .MoveLast: .MoveFirst
                                    .Find "ID_Bancos=" & txtIDBanco.Text
                                    If Not rstBanco.EOF Then
                                       If MsgBox("Banco já existe. Deseja altera-lo ?", _
                                          vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                          "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                          Inclusao = False
                                      Else
                                          .AddNew
                                          Inclusao = True
                                      End If
                                End If
                     
                                !ID_Empresa = EmpresaID
                                !numero = IIf(Trim(txtNumero.Text) = vbNullString, Null, txtNumero.Text)
                                !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                                !Agencia = IIf(Trim(txtAgencia.Text) = vbNullString, Null, txtAgencia.Text)
                                !DigitoAgencia = IIf(Trim(txtDigitoAgencia.Text) = vbNullString, Null, txtDigitoAgencia.Text)
                                !ContaCorrente = IIf(Trim(txtContaCorrente.Text) = vbNullString, Null, txtContaCorrente.Text)
                                !Digito = IIf(Trim(txtDigito.Text) = vbNullString, Null, txtDigito.Text)
                                !CodigoCedente = IIf(Trim(txtCodigoCedente.Text) = vbNullString, Null, txtCodigoCedente.Text)
                                !InicioNossoNumero = IIf(Trim(txtInicioNossoNumero.Text) = vbNullString, Null, txtInicioNossoNumero.Text)
                                !DataLimite = IIf(Trim(txtDataLimite.Text) = vbNullString, Null, txtDataLimite.Text)
                                !SequenciaArquivoRemessa = IIf(Trim(txtSequenciaArquivoRemessa.Text) = vbNullString, Null, txtSequenciaArquivoRemessa.Text)
                                !DiasProtesto = IIf(Trim(txtDiasProtesto.Text) = vbNullString, Null, txtDiasProtesto.Text)
                                !Carteira = IIf(Trim(txtCarteira.Text) = vbNullString, Null, txtCarteira.Text)
                                !Multa = IIf(Trim(txtMulta.Text) = vbNullString, 0, Replace(txtMulta.Text, ",", "."))
                                !JurosDiarios = IIf(Trim(txtJurosDiarios.Text) = vbNullString, 0, Replace(txtJurosDiarios.Text, ",", "."))
                                !LocalPagamento = IIf(Trim(txtLocalPagamento.Text) = vbNullString, Null, txtLocalPagamento.Text)
                                !InformacaoCaixa1 = IIf(Trim(txtInformacaoCaixa1.Text) = vbNullString, Null, txtInformacaoCaixa1.Text)
                                !InformacaoCaixa2 = IIf(Trim(txtInformacaoCaixa2.Text) = vbNullString, Null, txtInformacaoCaixa2.Text)
                                !InformacaoCaixa3 = IIf(Trim(txtInformacaoCaixa3.Text) = vbNullString, Null, txtInformacaoCaixa3.Text)
                                !PathArquivoRemessa = IIf(Trim(txtPathArquivoRemessa.Text) = vbNullString, Null, txtPathArquivoRemessa.Text)
                                !PathRemessaRetorno = IIf(Trim(txtPathRemessaRetorno.Text) = vbNullString, Null, txtPathRemessaRetorno.Text)
                                !ID_LayoutRemessa = CmbLayoutRemessa.id
                                !ID_CodigoProtesto = CmbCodigoProtesto.id
                                
                                If IsNull(!DataCadastro) Then !DataCadastro = Date
                                .Update
                                .Requery
                                If Inclusao Then txtIDBanco.Text = CnnConexao.Execute("Select max(ID_Bancos) From Cadastro_Bancos")(0).Value
                                
                                SToLoadAlteracao txtIDBanco.Text
                                MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                                SPosicionamento
                        End With
GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        MsgBox "Erro ao Gravar Cliente no Banco de Dados !", vbExclamation + vbOKOnly, "Consistencia de Dados"
End Sub

Private Sub SToNew()
        Dim Controles As Control
      
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
                  For Each Controles In Me.Controls
                       If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                  Next
                  CmbCodigoProtesto.id = 0
                  CmbLayoutRemessa.id = 0
                  CmbLayoutRemessa.Text = vbNullString
                  txtNumero.SetFocus
                  LockButton False
                  Let pRecordCountActual = rstBanco.RecordCount
                  S_ShotCutKeyBaseboard rstBanco.AbsolutePosition, rstBanco.RecordCount, Me
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoadAlteracao(argID As Long)
       On Error GoTo GoSToLoad

        Set rstBanco = CreateObject("ADODB.RecordSet")
        Set rstBanco.ActiveConnection = CnnConexao
            rstBanco.Open SqlView, , adOpenKeyset, adCmdTable

       txtAutomatico.Text = argID

GoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
      
           On Error GoTo GoSToLoad

           SToNew
           With rstBanco
            
                If .EOF Or .BOF Then GoTo GoSToLoad
                
                S_Message "Carregando informação do banco de dados..."
                                txtIDBanco.Text = !ID_Bancos
                                If Not IsNull(!numero) Then txtNumero.Text = rstBanco!numero
                                If Not IsNull(!Nome) Then txtNome.Text = rstBanco!Nome
                                If Not IsNull(!Agencia) Then txtAgencia.Text = !Agencia
                                If Not IsNull(!DigitoAgencia) Then txtDigitoAgencia.Text = !DigitoAgencia
                                If Not IsNull(!ContaCorrente) Then txtContaCorrente.Text = !ContaCorrente
                                If Not IsNull(!Digito) Then txtDigito.Text = !Digito
                                If Not IsNull(!CodigoCedente) Then txtCodigoCedente.Text = !CodigoCedente
                                If Not IsNull(!InicioNossoNumero) Then txtInicioNossoNumero.Text = !InicioNossoNumero
                                If Not IsNull(!DataLimite) Then txtDataLimite.Text = !DataLimite
                                If Not IsNull(!SequenciaArquivoRemessa) Then txtSequenciaArquivoRemessa.Text = !SequenciaArquivoRemessa
                                If Not IsNull(!DiasProtesto) Then txtDiasProtesto.Text = !DiasProtesto
                                If Not IsNull(!Carteira) Then txtCarteira.Text = !Carteira
                                If Not IsNull(!Multa) Then txtMulta.Text = Format(!Multa, cMaskCurrency)
                                If Not IsNull(!JurosDiarios) Then txtJurosDiarios.Text = Format(!JurosDiarios, cMaskCurrency)
                                If Not IsNull(!DiasProtesto) Then txtDiasProtesto.Text = !DiasProtesto
                                If Not IsNull(!LocalPagamento) Then txtLocalPagamento.Text = !LocalPagamento
                                If Not IsNull(!InformacaoCaixa1) Then txtInformacaoCaixa1.Text = !InformacaoCaixa1
                                If Not IsNull(!InformacaoCaixa2) Then txtInformacaoCaixa2.Text = !InformacaoCaixa2
                                If Not IsNull(!InformacaoCaixa3) Then txtInformacaoCaixa3.Text = !InformacaoCaixa3
                                If Not IsNull(!PathArquivoRemessa) Then txtPathArquivoRemessa.Text = !PathArquivoRemessa
                                If Not IsNull(!PathRemessaRetorno) Then txtPathRemessaRetorno.Text = !PathRemessaRetorno
                                If Not IsNull(!ID_CodigoProtesto) Then CmbCodigoProtesto.id = !ID_CodigoProtesto
                                If Not IsNull(!ID_LayoutRemessa) Then CmbLayoutRemessa.id = !ID_LayoutRemessa
                                S_ShotCutKeyBaseboard rstBanco.AbsolutePosition, rstBanco.RecordCount, Me
           End With
        
GoSToLoad:
        S_EndOFMessage
End Sub

Private Function FBanco(Campo As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistência dos dados..."
        Select Case Campo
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
                                 "O Campo Número está vazio.  Seu preenchimento é obrigatório.", _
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
                  Case "Nome": txtNome.SetFocus
                  Case "Numero": txtNumero.SetFocus
           End Select
        End If
        FBanco = Flag
        
        S_EndOFMessage
End Function

Private Sub ButtonCommPath_Click(Index As Integer)
         With CommonDialogConfig
               .InitDir = App.Path
        
               Select Case Index
                        Case 0: .FileName = "*.*"
                        Case 1: .FileName = "*.*"
                End Select
                .Action = 2
            
                If Not .CancelError Then
                   Select Case Index
                            Case 0: txtPathArquivoRemessa.Text = Left(.FileName, InStrRev(.FileName, "\", True))
                            Case 1: txtPathRemessaRetorno.Text = Left(.FileName, InStrRev(.FileName, "\", True))
                    End Select
               End If
      End With

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
           Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "BANC_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "BANC_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "BANC_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "BANC_SAVE") Then SToSave
                   Case vbKeyF8: If F_Password(IDUsuario, "BANC_NEW") Then SToNew
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "BANC_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "BANC_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "BANC_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "BANC_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
           End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Janela da Cadastro - Bancos"
                  Let VersaoWin = "V1.0.0.0 - "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
                  Me.Top = 120
                  Label1.BackColor = &HC0C0C0
                  Label4.BackColor = &HC0C0C0
        
        S_Message "Verificando se existe arquivo..."
                  FlagBanco = F_ResearchTables("Cadastro_Bancos")
                        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * from Cadastro_Bancos " & _
                                     "Where Cadastro_Bancos.FlagExclusao=False " & _
                                     " Order By Cadastro_Bancos.Nome"
    
        S_Message "Abrindo banco de dados..."
                  Set rstBanco = CreateObject("ADODB.RecordSet")
                  Set rstBanco.ActiveConnection = CnnConexao
                      rstBanco.Open SqlView, , adOpenKeyset, adCmdTable
    
        S_Message "Configuração local..."
                  S_ShotCutKeyBaseboard rstBanco.AbsolutePosition, rstBanco.RecordCount, Me
                  Let pRecordCountActual = rstBanco.RecordCount
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  SCombos
        S_Senha
        
errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstBanco.Close
        Set rstBanco = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
     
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


Private Sub txtAgencia_GotFocus()
         With txtAgencia
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtAgencia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDigitoAgencia.SetFocus
End Sub

Private Sub txtAgencia_LostFocus()
        txtAgencia.BackColor = IniColorLostFocus
End Sub

Private Sub txtDiasProtesto_GotFocus()
        With txtDiasProtesto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDiasProtesto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtCarteira.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtDiasProtesto_LostFocus()
         txtDiasProtesto.BackColor = IniColorLostFocus
End Sub

Private Sub txtDigito_GotFocus()
        With txtDigito
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDigito_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCodigoCedente.SetFocus
End Sub

Private Sub txtDigito_LostFocus()
       txtDigito.BackColor = IniColorLostFocus
End Sub



Private Sub txtDigitoAgencia_GotFocus()
         With txtDigitoAgencia
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDigitoAgencia_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtContaCorrente.SetFocus
End Sub

Private Sub txtDigitoAgencia_LostFocus()
         txtDigitoAgencia.BackColor = IniColorLostFocus
End Sub

Private Sub txtInformacaoCaixa2_GotFocus()
        With txtInformacaoCaixa2
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInformacaoCaixa2_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtInformacaoCaixa3.SetFocus
End Sub

Private Sub txtInformacaoCaixa2_LostFocus()
         txtInformacaoCaixa2.BackColor = IniColorLostFocus
End Sub

Private Sub txtJurosDiarios_GotFocus()
        With txtJurosDiarios
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtJurosDiarios_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtMulta.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtJurosDiarios_LostFocus()
         txtJurosDiarios.BackColor = IniColorLostFocus
End Sub


Private Sub txtLocalPagamento_GotFocus()
          With txtLocalPagamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLocalPagamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtInformacaoCaixa1.SetFocus
End Sub

Private Sub txtLocalPagamento_LostFocus()
        txtLocalPagamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumero_GotFocus()
        With txtNumero
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPathArquivoRemessa_GotFocus()
        With txtPathArquivoRemessa
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub


Private Sub txtPathArquivoRemessa_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtPathRemessaRetorno.SetFocus
End Sub

Private Sub txtPathArquivoRemessa_LostFocus()
        txtPathArquivoRemessa.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstBanco
                   .MoveLast: .MoveFirst
                  .Find "ID_Bancos=" & txtAutomatico.Text
                  If Not .EOF Then SToLoad
           End With
        End If
End Sub



Private Sub txtCodigoCedente_GotFocus()
        With txtCodigoCedente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoCedente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtInicioNossoNumero.SetFocus
End Sub

Private Sub txtCodigoCedente_LostFocus()
        txtCodigoCedente.BackColor = IniColorLostFocus
End Sub

Private Sub txtContaCorrente_GotFocus()
        With txtContaCorrente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContaCorrente_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtDigito.SetFocus
End Sub

Private Sub txtContaCorrente_LostFocus()
         txtContaCorrente.BackColor = IniColorLostFocus
End Sub


Private Sub txtMulta_GotFocus()
         With txtMulta
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMulta_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            txtLocalPagamento.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtMulta_LostFocus()
         txtMulta.BackColor = IniColorLostFocus
End Sub

Private Sub txtInformacaoCaixa1_GotFocus()
        With txtInformacaoCaixa1
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInformacaoCaixa1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtInformacaoCaixa2.SetFocus
End Sub

Private Sub txtInformacaoCaixa1_LostFocus()
         txtInformacaoCaixa1.BackColor = IniColorLostFocus
End Sub


Private Sub txtInformacaoCaixa3_GotFocus()
         With txtInformacaoCaixa3
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInformacaoCaixa3_KeyPress(KeyAscii As Integer)
           If KeyAscii = vbKeyReturn Then txtPathArquivoRemessa.SetFocus
End Sub

Private Sub txtInformacaoCaixa3_LostFocus()
         txtInformacaoCaixa3.BackColor = IniColorLostFocus
End Sub

Private Sub txtInicioNossoNumero_GotFocus()
         With txtInicioNossoNumero
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInicioNossoNumero_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            txtDataLimite.SetFocus
         ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
         End If
End Sub

Private Sub txtInicioNossoNumero_LostFocus()
        txtInicioNossoNumero.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        LockButton True
        CadastroBancos.Caption = "Cadastro de Bancos " & txtNumero.Text & " - " & txtNome.Text
        S_EndOFMessage
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAgencia.SetFocus
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FBanco("Numero") Then
                           txtNumero.Text = F_Zero(txtNumero.Text, 3)
                           With rstBanco
                                If .RecordCount > 0 Then .MoveFirst
                                .Find "Numero=" & txtNumero.Text
                                If Not .EOF Then SToLoad
                           End With
            End If
            txtNome.SetFocus
         End If
         S_EndOFMessage
End Sub

Private Sub txtNumero_LostFocus()
        With txtNumero
             .BackColor = IniColorLostFocus
             .Text = F_Zero(.Text, 3)
        End With
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
End Sub

Private Sub txtPathRemessaRetorno_GotFocus()
        With txtPathRemessaRetorno
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPathRemessaRetorno_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtPathRemessaRetorno_LostFocus()
         txtPathRemessaRetorno.BackColor = IniColorLostFocus
End Sub

Private Sub txtCarteira_GotFocus()
        With txtCarteira
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCarteira_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtJurosDiarios.SetFocus
End Sub

Private Sub txtCarteira_LostFocus()
         txtCarteira.BackColor = IniColorLostFocus
End Sub


Private Sub txtDataLimite_GotFocus()
        With txtDataLimite
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDataLimite_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSequenciaArquivoRemessa.SetFocus
End Sub

Private Sub txtDataLimite_LostFocus()
        txtDataLimite.BackColor = IniColorLostFocus
End Sub

Private Sub txtSequenciaArquivoRemessa_GotFocus()
        With txtSequenciaArquivoRemessa
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSequenciaArquivoRemessa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDiasProtesto.SetFocus
End Sub

Private Sub txtSequenciaArquivoRemessa_LostFocus()
        txtSequenciaArquivoRemessa.BackColor = IniColorLostFocus
End Sub
