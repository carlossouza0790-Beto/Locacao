VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form VendasRepresentante 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Representantes"
   ClientHeight    =   7125
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11970
   ForeColor       =   &H00808000&
   Icon            =   "Vendas_Representante.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7125
   ScaleWidth      =   11970
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   59
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   60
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
         Picture         =   "Vendas_Representante.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   61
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
         Picture         =   "Vendas_Representante.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   62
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
         Picture         =   "Vendas_Representante.frx":107B
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   63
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
         Picture         =   "Vendas_Representante.frx":1278
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   64
         ToolTipText     =   "Exclusão do Representante"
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
         Picture         =   "Vendas_Representante.frx":1481
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   65
         ToolTipText     =   "Gravar ou Alterar um Representante"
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
         Picture         =   "Vendas_Representante.frx":1668
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   66
         ToolTipText     =   "Incluir um novo Representante"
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
         Picture         =   "Vendas_Representante.frx":17F3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   67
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
         Picture         =   "Vendas_Representante.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   68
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
         Picture         =   "Vendas_Representante.frx":1B99
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   69
         ToolTipText     =   "Sair do cadastro de Representantes"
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
         Picture         =   "Vendas_Representante.frx":1D73
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin MSComctlLib.ListView ListViewRepresentante 
      Height          =   4335
      Left            =   -10800
      TabIndex        =   42
      Top             =   840
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   7646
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
   Begin TabDlg.SSTab SSTabRepresentante 
      Height          =   6135
      Left            =   30
      TabIndex        =   19
      Top             =   120
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10821
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BackColor       =   12632256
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
      TabCaption(0)   =   "Representante"
      TabPicture(0)   =   "Vendas_Representante.frx":1F67
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameRepresentante(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Comissão"
      TabPicture(1)   =   "Vendas_Representante.frx":1F83
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameRepresentante(1)"
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameRepresentante 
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
         TabIndex        =   35
         ToolTipText     =   "c"
         Top             =   105
         Width           =   10215
         Begin VB.TextBox txtComissaoFuros 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   50
            TabIndex        =   54
            Top             =   1680
            Width           =   855
         End
         Begin VB.TextBox txtComissaoRenovacao 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   50
            TabIndex        =   48
            Top             =   1320
            Width           =   855
         End
         Begin VB.TextBox txtComissaoManutencao 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   50
            TabIndex        =   47
            Top             =   960
            Width           =   855
         End
         Begin VB.TextBox txtComissaoLocacao 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   50
            TabIndex        =   13
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtContaCorrente 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3000
            TabIndex        =   17
            Top             =   3120
            Width           =   2295
         End
         Begin VB.TextBox txtagencia 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   50
            TabIndex        =   16
            Top             =   2760
            Width           =   2295
         End
         Begin VB.VScrollBar VScrollRepresentante 
            Height          =   375
            Left            =   3840
            Max             =   31
            TabIndex        =   41
            Top             =   2040
            Value           =   1
            Width           =   255
         End
         Begin SimpleCombo.Combo comBanco 
            Height          =   315
            Left            =   3000
            TabIndex        =   15
            Top             =   2400
            Width           =   2295
            _ExtentX        =   4048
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
         Begin VB.TextBox txtObservacaoComissao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   1935
            Left            =   3000
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   18
            Top             =   3480
            Width           =   6975
         End
         Begin VB.TextBox txtMelhorDia 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3015
            MaxLength       =   10
            TabIndex        =   14
            Top             =   2040
            Width           =   855
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Comissão Furos:"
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
            Left            =   1335
            TabIndex        =   56
            Top             =   1680
            Width           =   1620
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Left            =   3960
            TabIndex        =   55
            Top             =   1680
            Width           =   180
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Comissão Renovação:"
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
            Index           =   21
            Left            =   795
            TabIndex        =   53
            Top             =   1320
            Width           =   2160
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Comissão Manutenção:"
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
            Left            =   660
            TabIndex        =   52
            Top             =   960
            Width           =   2295
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Left            =   3960
            TabIndex        =   51
            Top             =   1320
            Width           =   180
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Left            =   3960
            TabIndex        =   50
            Top             =   960
            Width           =   180
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Left            =   3960
            TabIndex        =   49
            Top             =   600
            Width           =   180
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Comissão Locação:"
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
            Left            =   1050
            TabIndex        =   43
            Top             =   600
            Width           =   1905
         End
         Begin VB.Image imaRepresentante 
            Height          =   480
            Index           =   1
            Left            =   10680
            Picture         =   "Vendas_Representante.frx":1F9F
            Top             =   720
            Width           =   480
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   13
            Left            =   1695
            TabIndex        =   40
            ToolTipText     =   "Observações gerais..."
            Top             =   3480
            Width           =   1260
         End
         Begin VB.Label labCliente 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Banco:"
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
            Left            =   2265
            TabIndex        =   39
            ToolTipText     =   "Complemento do endereço de cobranca. (ex: apto, bloco etc...)"
            Top             =   2400
            Width           =   690
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Melhor dia para pagamento:"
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
            Left            =   180
            TabIndex        =   38
            ToolTipText     =   "Número do endereço de cobrança..."
            Top             =   2040
            Width           =   2775
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Conta:"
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
            Left            =   2280
            TabIndex        =   37
            ToolTipText     =   "Cidade do endereço de cobrança..."
            Top             =   3120
            Width           =   675
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Agência:"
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
            Left            =   2085
            TabIndex        =   36
            ToolTipText     =   "Bairro do endereço de cobrança..."
            Top             =   2760
            Width           =   870
         End
      End
      Begin VB.Frame FrameRepresentante 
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
         TabIndex        =   20
         Top             =   45
         Width           =   10215
         Begin VB.CommandButton butCep 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   2760
            Picture         =   "Vendas_Representante.frx":2869
            Style           =   1  'Graphical
            TabIndex        =   70
            Top             =   1440
            Width           =   375
         End
         Begin VB.TextBox txtCelular 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   45
            Top             =   3240
            Width           =   6615
         End
         Begin VB.TextBox txtTelefone 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   57
            Top             =   2880
            Width           =   6615
         End
         Begin VB.TextBox txtEmail 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   11
            Top             =   3600
            Width           =   6615
         End
         Begin MSMask.MaskEdBox MasCep 
            Height          =   300
            Left            =   1560
            TabIndex        =   4
            Top             =   1440
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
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
         Begin VB.TextBox txtFantasia 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   3
            Top             =   720
            Width           =   7935
         End
         Begin VB.TextBox txtInscricaoEstadual 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   7440
            MaxLength       =   20
            TabIndex        =   1
            Top             =   1080
            Width           =   2055
         End
         Begin VB.TextBox txtEstado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9120
            MaxLength       =   2
            TabIndex        =   10
            Top             =   2520
            Width           =   735
         End
         Begin VB.TextBox txtCidade 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   5040
            MaxLength       =   50
            TabIndex        =   9
            Top             =   2520
            Width           =   3135
         End
         Begin VB.TextBox txtBairro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   8
            Top             =   2520
            Width           =   2535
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
            Left            =   5520
            MaxLength       =   20
            TabIndex        =   32
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtIDRepresentante 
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
            Left            =   6480
            Locked          =   -1  'True
            TabIndex        =   31
            Top             =   1440
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   1380
            Left            =   1560
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   12
            Top             =   3975
            Width           =   6615
         End
         Begin VB.TextBox txtComplemento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   7
            Top             =   2160
            Width           =   6615
         End
         Begin VB.TextBox txtNro 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9120
            MaxLength       =   5
            TabIndex        =   6
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtCnpj 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   20
            TabIndex        =   0
            Top             =   1080
            Width           =   2415
         End
         Begin VB.TextBox txtNome 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   60
            TabIndex        =   2
            Top             =   360
            Width           =   7935
         End
         Begin VB.TextBox txtEndereco 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   5
            Top             =   1800
            Width           =   6615
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Celular:"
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
            Index           =   24
            Left            =   705
            TabIndex        =   46
            ToolTipText     =   "Nome completo do cliente"
            Top             =   3240
            Width           =   750
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Telefone:"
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
            Left            =   510
            TabIndex        =   58
            ToolTipText     =   "Nome completo do cliente"
            Top             =   2880
            Width           =   945
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   14
            Left            =   765
            TabIndex        =   44
            ToolTipText     =   "Nome completo do cliente"
            Top             =   3600
            Width           =   690
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Apelido:"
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
            Left            =   660
            TabIndex        =   34
            ToolTipText     =   "Nome fantasia ou um apelido na qual se refere ao cliente..."
            Top             =   720
            Width           =   795
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "RG:"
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
            Left            =   6960
            TabIndex        =   33
            ToolTipText     =   "Inscrição Estatual..."
            Top             =   1080
            Width           =   345
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   10
            Left            =   195
            TabIndex        =   30
            ToolTipText     =   "Observações gerais..."
            Top             =   3960
            Width           =   1260
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   6
            Left            =   45
            TabIndex        =   29
            ToolTipText     =   "Complemento do endereço (Ex: Apt, Bloco, andar etc...)"
            Top             =   2160
            Width           =   1410
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   5
            Left            =   8640
            TabIndex        =   28
            ToolTipText     =   "Numero do endereço do cliente..."
            Top             =   1800
            Width           =   420
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   8
            Left            =   4200
            TabIndex        =   27
            ToolTipText     =   "Cidade onde se localiza o cliente..."
            Top             =   2520
            Width           =   750
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   7
            Left            =   8280
            TabIndex        =   26
            ToolTipText     =   "Estado onde se localiza o cliente..."
            Top             =   2520
            Width           =   765
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CPF:"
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
            Left            =   990
            TabIndex        =   25
            ToolTipText     =   "Código Nacional de pessoas Juridica..."
            Top             =   1080
            Width           =   465
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   3
            Left            =   990
            TabIndex        =   24
            ToolTipText     =   "Código de endereçamento postal..."
            Top             =   1440
            Width           =   465
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   9
            Left            =   810
            TabIndex        =   23
            ToolTipText     =   "Bairro onde de localiza o cliente..."
            Top             =   2520
            Width           =   645
         End
         Begin VB.Label LabelRepresentante 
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
            ForeColor       =   &H00404040&
            Height          =   240
            Index           =   4
            Left            =   450
            TabIndex        =   22
            ToolTipText     =   "Endereço completo do cliente..."
            Top             =   1800
            Width           =   1005
         End
         Begin VB.Label LabelRepresentante 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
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
            Left            =   825
            TabIndex        =   21
            ToolTipText     =   "Nome completo do cliente"
            Top             =   360
            Width           =   630
         End
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   9960
      TabIndex        =   71
      Top             =   6600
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
      Picture         =   "Vendas_Representante.frx":4563
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_Representante.frx":474C
      Top             =   6600
      Width           =   5700
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   12000
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
End
Attribute VB_Name = "VendasRepresentante"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstRepresentante As New ADODB.Recordset

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "VEND_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "VEND_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "VEND_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "VEND_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "VEND_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "VEND_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "VEND_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "VEND_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "VEND_NEW")

End Function
Private Sub SCloseAbas(argFlag As Boolean)
        With SSTabRepresentante
            .TabEnabled(1) = argFlag
        End With
        
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer
        
        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Representante"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Representantes"
            .PassVarWhoCheck = "Selecione aqui todos os Representantes"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroRepresentante_Code", "SPVendas_ReturnCadastroRepresentante")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Representante"
            .Show
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub


Private Sub SSearchIDGrid()
        Let SqlView = "ID_Representante=" & Trim(Mid$((ListViewRepresentante.SelectedItem.Key), 4, Len(ListViewRepresentante.SelectedItem.Key) - 3))
        With rstRepresentante
               If .RecordCount > 0 Then .MoveFirst
               .Find SqlView
               If Not .EOF Then
                  SToLoad
                  ListViewRepresentante.Visible = False
               End If
        End With
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstRepresentante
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


Private Function FRepresentante(aField As String, aAba As Integer) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        SSTabRepresentante.Tab = aAba
        Select Case aField
              
               Case "ContaCorrente"
                    If Trim(txtContaCorrente.Text) = vbNullString Then
                       S_ErroBox "Campo Vazio...", _
                                "A Conta Corrente está...", _
                                "Validação de CAmpos... "
                       Flag = False
                    End If
               Case "Agencia"
                    If Trim(txtAgencia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Agencia não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
               Case "MelhorDia"
                    If Trim(txtMelhorDia.Text) <> vbNullString Then
                       If Val(txtMelhorDia.Text) < 1 Or Val(txtMelhorDia.Text) > 31 Then
                          S_ErroBox "Intervalo fora do padrão...", _
                                   "O dia está fora do intervalo entre 1 e 31.  Informe neste intervalor.", _
                                   "Validação de Campo..."
                          Flag = False
                       End If
                    End If
               Case "Email"
                    If Trim(txtEmail) <> vbNullString Then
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
                                   "Este campo aceita somente NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                   "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
                          End If
                       End If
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
                                "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, porisso é importante o seu preenchimento.", _
                                "Validação de Campo..."
                       Flag = False
                    End If
                    If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                       If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                          If IniValidationCpf Then
                             S_ErroBox "O CPF é invalido", _
                                      "Pela conferencia dos numeros que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                      "Validação de Campos - CPF..."
                             Flag = False
                          End If
                       Else
                          If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left(txtCnpj.Text, 3) + "." + Mid(txtCnpj.Text, 4, 3) + "." + Mid(txtCnpj.Text, 7, 3) + "-" + Right(txtCnpj.Text, 2)
                       End If
                    Else
                       If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                          If IniValidationCnpj Then
                             S_ErroBox "O CNPJ é invalido", _
                                      "Pela conferencia dos numeros que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                      "Validação de Campos"
                             Flag = False
                          End If
                       Else
                          If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left(txtCnpj.Text, 2) + "." + Mid(txtCnpj.Text, 3, 3) + "." + Mid(txtCnpj.Text, 6, 3) + "/" + Mid(txtCnpj.Text, 9, 4) + "-" + Right(txtCnpj.Text, 2)
                       End If
                    End If
               Case "Estado"
                    If Trim(txtEstado.Text) <> vbNullString Then
                       Flag = is_States(txtEstado.Text)
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": txtEmail.SetFocus
                  Case "ContaCorrente": txtContaCorrente.SetFocus
                  Case "MelhorDia": txtMelhorDia.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
                  Case "Estado": txtEstado.SetFocus
           End Select
        End If
        FRepresentante = Flag
End Function



Private Sub SToLastRegister()
         If F_NavigateRegister(rstRepresentante, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstRepresentante, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstRepresentante, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstRepresentante, MOVE_FIRST, Me) Then SToLoad
End Sub
               
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Vendas_CadastroRepresentante|ID_Representante/Nome/Apelido|ID_Representante/Nome/Apelido|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
      
        On Error GoTo errGoSToExclude
        If Trim(txtIDRepresentante.Text) = vbNullString Then
           S_ErroBox "Sem Representante ativo...", _
                     "Para poder excluir é necessário que o Representante esteja ativo em tela.", _
                     "Exclusão cancelada..."
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir este Representante?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
                    If F_ExcludeRegister("Vendas_CadastroRepresentante", txtIDRepresentante.Text, "Representante") Then
                       MsgBox "Exclusão concluída com sucesso...", vbExclamation, "Exclusão de Registro"
                       SToNew
                       rstRepresentante.Requery
                    Else
                       MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                    End If
                    SPosicionamento
errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
        
        On Error GoTo GoSToSave
       
        Dim AbaAtual As Integer
        Let AbaAtual = SSTabRepresentante.Tab
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FRepresentante("Nome", 0) Then Exit Sub
                If Not FRepresentante("Email", 0) Then Exit Sub
                If Not FRepresentante("Estado", 0) Then Exit Sub
                        
        S_Message "Gravando..."
                With rstRepresentante
                        If Trim(txtIDRepresentante.Text) = vbNullString Or txtIDRepresentante.Text = "0" Then
                          .AddNew
                        Else
                            If .RecordCount > 0 Then .MoveFirst
                            .Find "ID_Representante=" & txtIDRepresentante.Text
                            If Not .EOF Then
                               If MsgBox("Representante já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                            Else
                                .AddNew
                            End If
                        End If
                        
                        'aba 0
                        !ID_Empresa = EmpresaID
                        !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                        !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                        !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                        !Apelido = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                        !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                        !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                        !numero = IIf(Trim(txtNro.Text) = vbNullString, Null, txtNro.Text)
                        !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                        !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                        !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                        !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                        !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                        !Celular = IIf(Trim(txtCelular.Text) = vbNullString, Null, txtCelular.Text)
                        !email = IIf(Trim(txtEmail.Text) = vbNullString, Null, txtEmail.Text)
                        !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                            
                        'aba 1
                        !ComissaoLocacao = IIf(Trim(txtComissaoLocacao.Text) = vbNullString, 0, CDbl(txtComissaoLocacao.Text))
                        !ComissaoManutencao = IIf(Trim(txtComissaoManutencao.Text) = vbNullString, 0, CDbl(txtComissaoManutencao.Text))
                        !ComissaoRenovacao = IIf(Trim(txtComissaoRenovacao.Text) = vbNullString, 0, CDbl(txtComissaoRenovacao.Text))
                        !ComissaoFuros = IIf(Trim(txtComissaoFuros.Text) = vbNullString, 0, CDbl(txtComissaoFuros.Text))
                        !MelhorDia = IIf(Trim(txtMelhorDia.Text) = vbNullString, Null, txtMelhorDia.Text)
                        !ID_Banco = comBanco.id
                        !Agencia = txtAgencia.Text
                        !ContaCorrente = IIf(Trim(txtContaCorrente.Text) = vbNullString, Null, txtContaCorrente.Text)
                        !ObservacaoComissao = IIf(Trim(txtObservacaoComissao.Text) = vbNullString, Null, txtObservacaoComissao.Text)
                        If IsNull(!DataCadastro) Then !DataCadastro = Date
                        .Update
                        txtIDRepresentante.Text = !ID_Representante
                        Rem ***
                        MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        If Not argFlag Then
                           SPosicionamento
                        Else
                           SSTabRepresentante.Tab = AbaAtual
                        End If
                        Rem ***
                 End With

GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtComissaoLocacao.Text = 0
        txtComissaoFuros.Text = 0
        txtComissaoManutencao = 0
        txtComissaoRenovacao = 0
        comBanco.id = 0
        
        MasCep.Text = cMaskCepText
        
        txtNome.SetFocus
        S_ShotCutKeyBaseboard rstRepresentante.AbsolutePosition, rstRepresentante.RecordCount, Me
        SSTabRepresentante.Tab = 0
errGoSToNew:
        S_EndOFMessage
End Sub


Private Sub SToLoad()
          
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstRepresentante
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Banco de Dados de Representantes está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                S_Message "Carregando do informação do banco de dados..."
                                txtIDRepresentante.Text = rstRepresentante!ID_Representante
                                If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                                If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                                If Not IsNull(!Nome) Then txtNome.Text = !Nome
                                If Not IsNull(!Apelido) Then txtFantasia.Text = !Apelido
                                If Not IsNull(!cep) Then MasCep.Text = !cep
                                If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                                If Not IsNull(!numero) Then txtNro.Text = !numero
                                If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                                If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                                If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                                If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                                If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                                If Not IsNull(!Celular) Then txtCelular.Text = !Celular
                                If Not IsNull(!email) Then txtEmail.Text = !email
                                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                                
                                If Not IsNull(!ComissaoLocacao) Then txtComissaoLocacao.Text = !ComissaoLocacao
                                If Not IsNull(!ComissaoManutencao) Then txtComissaoManutencao.Text = !ComissaoManutencao
                                If Not IsNull(!ComissaoRenovacao) Then txtComissaoRenovacao.Text = !ComissaoRenovacao
                                If Not IsNull(!ComissaoFuros) Then txtComissaoFuros.Text = !ComissaoFuros
                                If Not IsNull(!MelhorDia) Then txtMelhorDia.Text = !MelhorDia
                                If Not IsNull(!ID_Banco) Then comBanco.id = !ID_Banco
                                If Not IsNull(!Agencia) Then txtAgencia.Text = !Agencia
                                If Not IsNull(!ContaCorrente) Then txtContaCorrente.Text = !ContaCorrente
                                If Not IsNull(!ObservacaoComissao) Then txtObservacaoComissao.Text = !ObservacaoComissao
                                
                                
        End With
errGoSToLoad:
        S_EndOFMessage
       
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
             Select Case Index
                    Case 0
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "Estado"
            End Select
            .Show
        End With
End Sub

Private Sub butCep_Click()
        If MasCep.Text <> "_____-___" Then
                F_Cep F_OnlyNumbers(MasCep.Text)
                If CEP_Retorno = "1" Then
                     If Not IsNull(CEP_Rua) Then txtEndereco.Text = CEP_Logradouro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                     If Not IsNull(CEP_Cidade) Then txtCidade.Text = CEP_Cidade
                     If Not IsNull(CEP_Estado) Then txtEstado.Text = CEP_Estado
                     txtEndereco.SetFocus
                Else
                     S_ErroBox "CEP não encontrado na base dos Correios.", _
                               "Informe um CEP existente.", _
                               "Validação de CEP"
                     MasCep.SetFocus
                End If
        End If
End Sub

Private Sub comBanco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtAgencia.SetFocus
End Sub


Private Sub CommandButtonRodape_Click(Index As Integer)
        With SSTabRepresentante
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

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        With SSTabRepresentante
            Select Case KeyCode
                   Case vbKeyF4: SToReport
                   Case vbKeyF5: SToSearch
                   Case vbKeyF6: SToExclude
                   Case vbKeyF7: SToSave False
                   Case vbKeyF8: SToNew
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                   Case vbKeyEscape: SToExit
                   Case vbKeyControl: .Tab = Choose(.Tab + 1, 0, 1, 0)
            End Select
        End With
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
                  Let VersaoWin = "V1.0.0.3 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroRepresentante") Then GoTo GoF_ResearchTables
                  
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Vendas_CadastroRepresentante " & _
                                "Where FlagExclusao=False " & _
                                "Order By Nome"
                                             
        S_Message "Abrindo o arquivo de Representantes..."
                  Set rstRepresentante = CreateObject("ADODB.RecordSet")
                  Set rstRepresentante.ActiveConnection = CnnConexao
                      rstRepresentante.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  SSTabRepresentante.Tab = 0
                  S_ShotCutKeyBaseboard rstRepresentante.AbsolutePosition, rstRepresentante.RecordCount, Me
        
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                  S_Senha
                  SToNew
                  txtNome.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstRepresentante.Close
        Set rstRepresentante = Nothing
End Sub

Private Sub MasCep_GotFocus()
        MasCep.SelLength = MasCep.MaxLength
        MasCep.BackColor = IniColorGoFocus
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Cep", SSTabRepresentante.Tab) Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        With SSTabRepresentante
            Select Case Index
                    Case 9: SToExit
                    Case 8: SToNew
                    Case 7: SToSave False
                    Case 6: SToExclude
                    Case 5: SToSearch
                    Case 4: SToReport
                    Case 3: SToLastRegister
                    Case 2: SToNextRegister
                    Case 1: SToPreviousRegister
                    Case 0: SToFirstRegister
            End Select
        End With
End Sub

Private Sub SSTabRepresentante_Click(PreviousTab As Integer)
           Select Case SSTabRepresentante.Tab
                    Case 0
                         txtCnpj.SetFocus
                    Case 1
                         txtComissaoLocacao.SetFocus
           End Select
End Sub

Private Sub txtAgencia_GotFocus()
        txtAgencia.SelLength = txtAgencia.MaxLength
        txtAgencia.BackColor = IniColorGoFocus
End Sub

Private Sub txtAgencia_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then txtContaCorrente.SetFocus
End Sub

Private Sub txtAgencia_LostFocus()
        txtAgencia.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Representante..."
                    If Trim(txtAutomatico.Text) <> vbNullString Then
                        With rstRepresentante
                               If .RecordCount > 0 Then .MoveFirst
                               .Find "ID_Representante=" & txtAutomatico.Text
                               If Not .EOF Then SToLoad
                        End With
                    End If
                    
        S_EndOFMessage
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

Private Sub txtCelular_GotFocus()
        With txtCelular
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCelular_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub txtCelular_LostFocus()
         txtCelular.BackColor = IniColorLostFocus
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

Private Sub txtCnpj_GotFocus()
        txtCnpj.SelLength = txtCnpj.MaxLength
        txtCnpj.BackColor = IniColorGoFocus
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Cnpj", SSTabRepresentante.Tab) Then
              With rstRepresentante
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


Private Sub txtComissaoFuros_GotFocus()
         With txtComissaoFuros
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComissaoFuros_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtMelhorDia.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtComissaoFuros_LostFocus()
         txtComissaoFuros.BackColor = IniColorLostFocus
End Sub

Private Sub txtComissaoManutencao_GotFocus()
        With txtComissaoManutencao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtComissaoManutencao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComissaoRenovacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtComissaoManutencao_LostFocus()
        txtComissaoManutencao.BackColor = IniColorLostFocus
End Sub


Private Sub txtComissaoRenovacao_GotFocus()
        txtComissaoRenovacao.SelLength = txtComissaoRenovacao.MaxLength
        txtComissaoRenovacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtComissaoRenovacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComissaoFuros.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtComissaoRenovacao_LostFocus()
        txtComissaoRenovacao.BackColor = IniColorLostFocus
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

Private Sub txtContaCorrente_GotFocus()
        txtContaCorrente.SelLength = txtContaCorrente.MaxLength
        txtContaCorrente.BackColor = IniColorGoFocus
End Sub

Private Sub txtContaCorrente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtObservacaoComissao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtContaCorrente_LostFocus()
        txtContaCorrente.BackColor = IniColorLostFocus
End Sub



Private Sub txtEmail_GotFocus()
        With txtEmail
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Email", 0) Then txtObservacao.SetFocus
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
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

Private Sub txtEstado_GotFocus()
        txtEstado.SelLength = txtEstado.MaxLength
        txtEstado.BackColor = IniColorGoFocus
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Estado", SSTabRepresentante.Tab) Then txtEmail.SetFocus
       End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_GotFocus()
        txtFantasia.SelLength = txtFantasia.MaxLength
        txtFantasia.BackColor = IniColorGoFocus
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Fantasia", SSTabRepresentante.Tab) Then
              txtCnpj.SetFocus
           End If
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDRepresentante_Change()
        SCloseAbas (Trim(txtIDRepresentante.Text) <> vbNullString)
End Sub

Private Sub txtInscricaoestadual_GotFocus()
        txtInscricaoEstadual.SelLength = txtInscricaoEstadual.MaxLength
        txtInscricaoEstadual.BackColor = IniColorGoFocus
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MasCep.SetFocus
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtMelhorDia_GotFocus()
        txtMelhorDia.SelLength = txtMelhorDia.MaxLength
        txtMelhorDia.BackColor = IniColorGoFocus
End Sub

Private Sub txtMelhorDia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("MelhorDia", SSTabRepresentante.Tab) Then comBanco.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtMelhorDia_LostFocus()
        txtMelhorDia.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FRepresentante("Nome", SSTabRepresentante.Tab) Then
              If Trim(txtIDRepresentante.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstRepresentante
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


Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabRepresentante.Tab = SSTabRepresentante.Tab + 1
          ' txtValorComissao.SetFocus
        End If
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacaoComissao_GotFocus()
        txtObservacaoComissao.SelLength = txtObservacaoComissao.MaxLength
        txtObservacaoComissao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacaoComissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave False
End Sub

Private Sub txtObservacaoComissao_LostFocus()
        txtObservacaoComissao.BackColor = IniColorLostFocus
End Sub


Private Sub txtComissaoLocacao_GotFocus()
        txtComissaoLocacao.SelLength = txtComissaoLocacao.MaxLength
        txtComissaoLocacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtComissaoLocacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               txtComissaoManutencao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtComissaoLocacao_LostFocus()
        txtComissaoLocacao.BackColor = IniColorLostFocus
End Sub


Private Sub txtTelefone_GotFocus()
        txtTelefone.SelLength = txtTelefone.MaxLength
        txtTelefone.BackColor = IniColorGoFocus
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCelular.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
         txtTelefone.BackColor = IniColorLostFocus
End Sub

Private Sub VScrollRepresentante_Change()
        txtMelhorDia.Text = VScrollRepresentante.Value
End Sub
