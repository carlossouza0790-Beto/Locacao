VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form EventoPainelDoEmpresario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Painel do Empresário"
   ClientHeight    =   8610
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   18195
   Icon            =   "Eventos_PainelDoEmpresario.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8610
   ScaleWidth      =   18195
   Begin TabDlg.SSTab SSTab1 
      Height          =   4095
      Left            =   120
      TabIndex        =   3
      Top             =   4320
      Width           =   17925
      _ExtentX        =   31618
      _ExtentY        =   7223
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   -2147483627
      ForeColor       =   8421504
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Vendas Mensais"
      TabPicture(0)   =   "Eventos_PainelDoEmpresario.frx":0C9A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "PictureGraficoVendas(11)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Vendas X Despesas"
      TabPicture(1)   =   "Eventos_PainelDoEmpresario.frx":0CB6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "PictureGraficoVendas(0)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.PictureBox PictureGraficoVendas 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         FillColor       =   &H000000FF&
         ForeColor       =   &H80000008&
         Height          =   3615
         Index           =   0
         Left            =   -74880
         ScaleHeight     =   239
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   1183
         TabIndex        =   83
         Top             =   360
         Width           =   17775
         Begin VB.Label LblDespesasPrevisaoSetembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11040
            TabIndex        =   175
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoAgosto 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9720
            TabIndex        =   174
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoJunho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7320
            TabIndex        =   173
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LblDespesasPrevisaoOutubro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12360
            TabIndex        =   172
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoMaio 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6120
            TabIndex        =   171
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LblDespesasPrevisaoDezembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15000
            TabIndex        =   170
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoNovembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   13680
            TabIndex        =   169
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoAbril 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4920
            TabIndex        =   168
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LblDespesasPrevisaoMarco 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3600
            TabIndex        =   167
            Top             =   1560
            Width           =   1215
         End
         Begin VB.Label LblDespesasPrevisaoJulho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8520
            TabIndex        =   166
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LblDespesasPrevisaoTotal 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   16320
            TabIndex        =   165
            Top             =   1560
            Width           =   1455
         End
         Begin VB.Label LblDespesasPrevisaoJaneiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1200
            TabIndex        =   164
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LblDespesasPrevisaoFevereiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            TabIndex        =   163
            Top             =   1560
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Provisão:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   0
            Left            =   75
            TabIndex        =   162
            Top             =   1560
            Width           =   915
         End
         Begin VB.Line Line3 
            X1              =   72
            X2              =   1184
            Y1              =   128
            Y2              =   128
         End
         Begin VB.Label LblResultadoFinal 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   16320
            TabIndex        =   139
            Top             =   2040
            Width           =   1455
         End
         Begin VB.Label LblResultadoNovembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   13680
            TabIndex        =   138
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoDezembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15000
            TabIndex        =   137
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoFevereiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            TabIndex        =   136
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LblResultadoMarco 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3600
            TabIndex        =   135
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoAbril 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4920
            TabIndex        =   134
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LblResultadoMaio 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6120
            TabIndex        =   133
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LblResultadoJunho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7320
            TabIndex        =   132
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LblResultadoJulho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8520
            TabIndex        =   131
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LblResultadoAgosto 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9720
            TabIndex        =   130
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoSetembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11040
            TabIndex        =   129
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoOutubro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12360
            TabIndex        =   128
            Top             =   2040
            Width           =   1215
         End
         Begin VB.Label LblResultadoJaneiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1200
            TabIndex        =   127
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Resultado:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   195
            Index           =   64
            Left            =   45
            TabIndex        =   126
            Top             =   2040
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Despesas:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   195
            Index           =   63
            Left            =   75
            TabIndex        =   125
            Top             =   1080
            Width           =   990
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Vendas:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   195
            Index           =   62
            Left            =   300
            TabIndex        =   124
            Top             =   600
            Width           =   765
         End
         Begin VB.Label LblDespesasTotal 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   16320
            TabIndex        =   123
            Top             =   1080
            Width           =   1455
         End
         Begin VB.Label LblVendasTotal 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   16320
            TabIndex        =   122
            Top             =   600
            Width           =   1455
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total"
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
            Height          =   240
            Index           =   86
            Left            =   16200
            TabIndex        =   121
            Top             =   240
            Width           =   555
         End
         Begin VB.Label LblDespesasJulho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8520
            TabIndex        =   120
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LabelaAnoAtualVendasDespesas 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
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
            Height          =   300
            Left            =   120
            TabIndex        =   119
            Top             =   180
            Width           =   975
         End
         Begin VB.Label LblDespesasMarco 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3600
            TabIndex        =   118
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasFevereiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            TabIndex        =   117
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LblDespesasAbril 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4920
            TabIndex        =   116
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LblDespesasNovembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   13680
            TabIndex        =   115
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasDezembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15000
            TabIndex        =   114
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasMaio 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6120
            TabIndex        =   113
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LblDespesasOutubro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12360
            TabIndex        =   112
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasJunho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7320
            TabIndex        =   111
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LblDespesasAgosto 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9720
            TabIndex        =   110
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasSetembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11040
            TabIndex        =   109
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label LblDespesasJaneiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1200
            TabIndex        =   108
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LblVendasMarco 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3600
            TabIndex        =   107
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasJaneiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1200
            TabIndex        =   106
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LblVendasJulho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8520
            TabIndex        =   105
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LblVendasSetembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11085
            TabIndex        =   104
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasAgosto 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9720
            TabIndex        =   103
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasJunho 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   7320
            TabIndex        =   102
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LblVendasOutubro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12360
            TabIndex        =   101
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasMaio 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6120
            TabIndex        =   100
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LblVendasDezembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15000
            TabIndex        =   99
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasNovembro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   13680
            TabIndex        =   98
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label LblVendasAbril 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4920
            TabIndex        =   97
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LblVendasFevereiro 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            TabIndex        =   96
            Top             =   600
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Dezembro"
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
            Height          =   240
            Index           =   61
            Left            =   14880
            TabIndex        =   95
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Agosto"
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
            Height          =   240
            Index           =   60
            Left            =   9600
            TabIndex        =   94
            Top             =   240
            Width           =   750
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Setembro"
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
            Height          =   240
            Index           =   59
            Left            =   10920
            TabIndex        =   93
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Outubro"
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
            Height          =   240
            Index           =   58
            Left            =   12240
            TabIndex        =   92
            Top             =   240
            Width           =   825
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Novembro"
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
            Height          =   240
            Index           =   57
            Left            =   13560
            TabIndex        =   91
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Abril"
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
            Height          =   240
            Index           =   56
            Left            =   4800
            TabIndex        =   90
            Top             =   240
            Width           =   495
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Maio"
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
            Height          =   240
            Index           =   55
            Left            =   6000
            TabIndex        =   89
            Top             =   240
            Width           =   525
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Junho"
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
            Height          =   240
            Index           =   54
            Left            =   7200
            TabIndex        =   88
            Top             =   240
            Width           =   630
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Julho"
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
            Height          =   240
            Index           =   53
            Left            =   8430
            TabIndex        =   87
            Top             =   240
            Width           =   570
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Março "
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
            Height          =   240
            Index           =   52
            Left            =   3675
            TabIndex        =   86
            Top             =   240
            Width           =   705
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fevereiro"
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
            Height          =   240
            Index           =   51
            Left            =   2460
            TabIndex        =   85
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Janeiro"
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
            Height          =   240
            Index           =   50
            Left            =   1230
            TabIndex        =   84
            Top             =   240
            Width           =   795
         End
      End
      Begin VB.PictureBox PictureGraficoVendas 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         FillColor       =   &H000000FF&
         ForeColor       =   &H80000008&
         Height          =   3495
         Index           =   11
         Left            =   120
         ScaleHeight     =   231
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   1167
         TabIndex        =   4
         Top             =   480
         Width           =   17535
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Janeiro"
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
            Height          =   240
            Index           =   3
            Left            =   1110
            TabIndex        =   82
            Top             =   240
            Width           =   795
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fevereiro"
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
            Height          =   240
            Index           =   14
            Left            =   2100
            TabIndex        =   81
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Março "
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
            Height          =   240
            Index           =   15
            Left            =   3675
            TabIndex        =   80
            Top             =   240
            Width           =   705
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Julho"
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
            Height          =   240
            Index           =   16
            Left            =   8550
            TabIndex        =   79
            Top             =   240
            Width           =   570
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Junho"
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
            Height          =   240
            Index           =   17
            Left            =   7320
            TabIndex        =   78
            Top             =   240
            Width           =   630
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Maio"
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
            Height          =   240
            Index           =   18
            Left            =   6240
            TabIndex        =   77
            Top             =   240
            Width           =   525
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Abril"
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
            Height          =   240
            Index           =   19
            Left            =   5040
            TabIndex        =   76
            Top             =   240
            Width           =   495
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Novembro"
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
            Height          =   240
            Index           =   20
            Left            =   12840
            TabIndex        =   75
            Top             =   240
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Outubro"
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
            Height          =   240
            Index           =   21
            Left            =   11880
            TabIndex        =   74
            Top             =   240
            Width           =   825
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Setembro"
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
            Height          =   240
            Index           =   22
            Left            =   10560
            TabIndex        =   73
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Agosto"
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
            Height          =   240
            Index           =   23
            Left            =   9600
            TabIndex        =   72
            Top             =   240
            Width           =   750
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Dezembro"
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
            Height          =   240
            Index           =   24
            Left            =   14040
            TabIndex        =   71
            Top             =   240
            Width           =   1080
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Janeiro"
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
            Height          =   240
            Index           =   25
            Left            =   1110
            TabIndex        =   70
            Top             =   1080
            Width           =   795
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Fevereiro"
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
            Height          =   240
            Index           =   26
            Left            =   2100
            TabIndex        =   69
            Top             =   1080
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Março "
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
            Height          =   240
            Index           =   27
            Left            =   3675
            TabIndex        =   68
            Top             =   1080
            Width           =   705
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Abril"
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
            Height          =   240
            Index           =   28
            Left            =   5040
            TabIndex        =   67
            Top             =   1080
            Width           =   495
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Maio"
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
            Height          =   240
            Index           =   29
            Left            =   6240
            TabIndex        =   66
            Top             =   1080
            Width           =   525
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Junho"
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
            Height          =   240
            Index           =   31
            Left            =   7320
            TabIndex        =   65
            Top             =   1080
            Width           =   630
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Julho"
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
            Height          =   240
            Index           =   32
            Left            =   8550
            TabIndex        =   64
            Top             =   1080
            Width           =   570
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Agosto"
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
            Height          =   240
            Index           =   33
            Left            =   9600
            TabIndex        =   63
            Top             =   1080
            Width           =   750
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Setembro"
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
            Height          =   240
            Index           =   30
            Left            =   10560
            TabIndex        =   62
            Top             =   1080
            Width           =   1020
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Outubro"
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
            Height          =   240
            Index           =   34
            Left            =   11880
            TabIndex        =   61
            Top             =   1080
            Width           =   825
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Novembro"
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
            Height          =   240
            Index           =   35
            Left            =   12840
            TabIndex        =   60
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Dezembro"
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
            Height          =   240
            Index           =   36
            Left            =   14040
            TabIndex        =   59
            Top             =   1080
            Width           =   1080
         End
         Begin VB.Label lblFevereiroAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2040
            TabIndex        =   58
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblAbrilAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4440
            TabIndex        =   57
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblNovembroAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12840
            TabIndex        =   56
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblDezembroAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   14040
            TabIndex        =   55
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblMaioAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   5640
            TabIndex        =   54
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblOutubroAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11640
            TabIndex        =   53
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblJunhoAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6840
            TabIndex        =   52
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblAgostoAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9240
            TabIndex        =   51
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblSetembroatual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   10485
            TabIndex        =   50
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblJulhoAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8040
            TabIndex        =   49
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblJaneiroAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   840
            TabIndex        =   48
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblMarcoAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3240
            TabIndex        =   47
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label lblJaneiroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   840
            TabIndex        =   46
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblSetembroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   10440
            TabIndex        =   45
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblAgostoAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   9240
            TabIndex        =   44
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblJunhoAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   6840
            TabIndex        =   43
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblOutubroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   11640
            TabIndex        =   42
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblMaioAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   5640
            TabIndex        =   41
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblDezembroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   14040
            TabIndex        =   40
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblNovembroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   12840
            TabIndex        =   39
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblAbrilAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   4440
            TabIndex        =   38
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblFevereiroAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2040
            TabIndex        =   37
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label lblMarcoAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   3240
            TabIndex        =   36
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Label LabelaAnoAtual 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   0
            TabIndex        =   35
            Top             =   180
            Width           =   735
         End
         Begin VB.Label LabelAnoAnterior 
            Alignment       =   2  'Center
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   0
            TabIndex        =   34
            Top             =   1005
            Width           =   735
         End
         Begin VB.Label lblJulhoAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   8040
            TabIndex        =   33
            Top             =   1320
            Width           =   1095
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   1
            Left            =   600
            Picture         =   "Eventos_PainelDoEmpresario.frx":0CD2
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   1
            Left            =   600
            Picture         =   "Eventos_PainelDoEmpresario.frx":0FDC
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   1
            Left            =   1020
            TabIndex        =   32
            Top             =   1800
            Width           =   795
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   2
            Left            =   1920
            Picture         =   "Eventos_PainelDoEmpresario.frx":12E6
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   2
            Left            =   1920
            Picture         =   "Eventos_PainelDoEmpresario.frx":15F0
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   2
            Left            =   2280
            TabIndex        =   31
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   2
            Left            =   3000
            TabIndex        =   30
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   3
            Left            =   3480
            TabIndex        =   29
            Top             =   1800
            Width           =   735
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   3
            Left            =   3120
            Picture         =   "Eventos_PainelDoEmpresario.frx":18FA
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   3
            Left            =   3120
            Picture         =   "Eventos_PainelDoEmpresario.frx":1C04
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   38
            Left            =   4200
            TabIndex        =   28
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   4
            Left            =   4680
            TabIndex        =   27
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   39
            Left            =   5400
            TabIndex        =   26
            Top             =   1800
            Width           =   210
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   4
            Left            =   4320
            Picture         =   "Eventos_PainelDoEmpresario.frx":1F0E
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   4
            Left            =   4320
            Picture         =   "Eventos_PainelDoEmpresario.frx":2218
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   5
            Left            =   5880
            TabIndex        =   25
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   40
            Left            =   6600
            TabIndex        =   24
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   6
            Left            =   7080
            TabIndex        =   23
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   41
            Left            =   10200
            TabIndex        =   22
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   42
            Left            =   9000
            TabIndex        =   21
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   43
            Left            =   7800
            TabIndex        =   20
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   7
            Left            =   8280
            TabIndex        =   19
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   8
            Left            =   9480
            TabIndex        =   18
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   9
            Left            =   10680
            TabIndex        =   17
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   10
            Left            =   11880
            TabIndex        =   16
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   11
            Left            =   13200
            TabIndex        =   15
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   44
            Left            =   12600
            TabIndex        =   14
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   45
            Left            =   1800
            TabIndex        =   13
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   46
            Left            =   11400
            TabIndex        =   12
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   47
            Left            =   13920
            TabIndex        =   11
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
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
            Index           =   48
            Left            =   15240
            TabIndex        =   10
            Top             =   1800
            Width           =   210
         End
         Begin VB.Label lblPercentual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Index           =   12
            Left            =   14400
            TabIndex        =   9
            Top             =   1800
            Width           =   735
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   5
            Left            =   5520
            Picture         =   "Eventos_PainelDoEmpresario.frx":2522
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   5
            Left            =   5520
            Picture         =   "Eventos_PainelDoEmpresario.frx":282C
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   6
            Left            =   6720
            Picture         =   "Eventos_PainelDoEmpresario.frx":2B36
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   7
            Left            =   7920
            Picture         =   "Eventos_PainelDoEmpresario.frx":2E40
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   8
            Left            =   9120
            Picture         =   "Eventos_PainelDoEmpresario.frx":314A
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   9
            Left            =   10320
            Picture         =   "Eventos_PainelDoEmpresario.frx":3454
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   10
            Left            =   11520
            Picture         =   "Eventos_PainelDoEmpresario.frx":375E
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   11
            Left            =   12720
            Picture         =   "Eventos_PainelDoEmpresario.frx":3A68
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaCima 
            Height          =   480
            Index           =   0
            Left            =   14040
            Picture         =   "Eventos_PainelDoEmpresario.frx":3D72
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   6
            Left            =   6720
            Picture         =   "Eventos_PainelDoEmpresario.frx":407C
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   7
            Left            =   7920
            Picture         =   "Eventos_PainelDoEmpresario.frx":4386
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   8
            Left            =   9120
            Picture         =   "Eventos_PainelDoEmpresario.frx":4690
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   9
            Left            =   10320
            Picture         =   "Eventos_PainelDoEmpresario.frx":499A
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   10
            Left            =   11520
            Picture         =   "Eventos_PainelDoEmpresario.frx":4CA4
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   11
            Left            =   12720
            Picture         =   "Eventos_PainelDoEmpresario.frx":4FAE
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Image SetaBaixo 
            Height          =   480
            Index           =   12
            Left            =   14040
            Picture         =   "Eventos_PainelDoEmpresario.frx":52B8
            Top             =   1680
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total"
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
            Height          =   240
            Index           =   5
            Left            =   16800
            TabIndex        =   8
            Top             =   240
            Width           =   555
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total"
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
            Height          =   240
            Index           =   6
            Left            =   16800
            TabIndex        =   7
            Top             =   1080
            Width           =   555
         End
         Begin VB.Label LblTotalAtual 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15720
            TabIndex        =   6
            Top             =   480
            Width           =   1695
         End
         Begin VB.Label LblTotalAnterior 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   15720
            TabIndex        =   5
            Top             =   1320
            Width           =   1695
         End
      End
   End
   Begin VB.Frame FramePainelAnalise 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   18135
      Begin MSComCtl2.MonthView MonthViewContas 
         Height          =   3960
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   4950
         _ExtentX        =   8731
         _ExtentY        =   6985
         _Version        =   393216
         ForeColor       =   0
         BackColor       =   -2147483633
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MonthBackColor  =   14737632
         StartOfWeek     =   128253953
         TitleForeColor  =   4210752
         TrailingForeColor=   12632064
         CurrentDate     =   38610
      End
      Begin VB.Label LblEquipamentosLocados 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   6000
         TabIndex        =   161
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label lblTicketMedio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   16320
         TabIndex        =   160
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label LblTituloTicketMedio 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Ticket Médio"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   15720
         TabIndex        =   159
         Top             =   2640
         Width           =   2175
      End
      Begin VB.Label LblTotalDeVendas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   16320
         TabIndex        =   157
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label LblContasaReceber 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   13920
         TabIndex        =   156
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label LblContasaPagar 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   11280
         TabIndex        =   155
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label LblEquipamentosReLocados 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   8640
         TabIndex        =   154
         Top             =   3000
         Width           =   1455
      End
      Begin VB.Label lblTituloEquipamentosReaLocados 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Equip. Realocados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   7800
         TabIndex        =   153
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label lblTituloContasAPagar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Contas a Pagar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   10440
         TabIndex        =   152
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label lblTituloContasAReceber 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Contas a Receber"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   13080
         TabIndex        =   151
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label lblTituloEquipamentosLocados 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Equip. Locados"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   5160
         TabIndex        =   150
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label LblTotalFuros 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   13800
         TabIndex        =   149
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label LblTituloFuros 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Total de Furos"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   13080
         TabIndex        =   148
         Top             =   1560
         Width           =   2415
      End
      Begin VB.Label LblTotalManutencao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   11280
         TabIndex        =   147
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label lblTituloManutencoes 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Total de Manutenções"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   10440
         TabIndex        =   146
         Top             =   1560
         Width           =   2415
      End
      Begin VB.Label LblTotalRenovacao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   8640
         TabIndex        =   145
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label lblTituloRenovacoes 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Total de Renovações"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   7800
         TabIndex        =   144
         Top             =   1560
         Width           =   2415
      End
      Begin VB.Label LblTotalLocacao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   6000
         TabIndex        =   143
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label lblTituloLocacoes 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Total de Locações"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   5160
         TabIndex        =   142
         Top             =   1560
         Width           =   2415
      End
      Begin VB.Label lblDataVendas 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   11040
         TabIndex        =   141
         Top             =   960
         Width           =   2175
      End
      Begin VB.Label LabelFinancas 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Movimento do Dia:"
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
         Index           =   1
         Left            =   8400
         TabIndex        =   140
         Top             =   960
         Width           =   2625
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Posição Diária de Vendas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   615
         Left            =   7320
         TabIndex        =   1
         Top             =   240
         Width           =   6255
      End
      Begin VB.Label LblTituloGeral 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Total Geral"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   15720
         TabIndex        =   158
         Top             =   1560
         Width           =   2175
      End
   End
   Begin VB.Image Image2 
      Height          =   495
      Left            =   7320
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Image Image1 
      Height          =   495
      Left            =   7320
      Top             =   4080
      Width           =   1215
   End
End
Attribute VB_Name = "EventoPainelDoEmpresario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Vendas(0 To 31) As Variant
Dim Debts(0 To 31) As Variant

Private Sub SToExit()
      Unload Me
End Sub
Private Sub SCoresTotais()
        lblTituloLocacoes.BackColor = RGB(128, 128, 128)
        LblTotalLocacao.BackColor = RGB(128, 128, 128)

        lblTituloRenovacoes.BackColor = RGB(210, 105, 30)
        LblTotalRenovacao.BackColor = RGB(210, 105, 30)
        
        lblTituloManutencoes.BackColor = RGB(0, 206, 209)
        LblTotalManutencao.BackColor = RGB(0, 206, 209)
        
        LblTituloFuros.BackColor = RGB(255, 165, 0)
        LblTotalFuros.BackColor = RGB(255, 165, 0)
        
        LblTituloGeral.BackColor = RGB(255, 215, 0)
        LblTotalDeVendas.BackColor = RGB(255, 215, 0)
        
        lblTituloEquipamentosLocados.BackColor = RGB(255, 140, 0)
        LblEquipamentosLocados.BackColor = RGB(255, 140, 0)
        
        lblTituloEquipamentosReaLocados.BackColor = RGB(131, 111, 255)
        LblEquipamentosReLocados.BackColor = RGB(131, 111, 255)
        
        lblTituloContasAPagar.BackColor = RGB(255, 0, 0)
        LblContasaPagar.BackColor = RGB(255, 0, 0)
        
        lblTituloContasAReceber.BackColor = RGB(127, 255, 0)
        LblContasaReceber.BackColor = RGB(127, 255, 0)
        
        LblTituloTicketMedio.BackColor = RGB(255, 140, 0)
        lblTicketMedio.BackColor = RGB(255, 140, 0)
        
        'PictureGraficoVendas(11).BackColor = RGB(255, 165, 0)
        PictureGraficoVendas(11).BackColor = RGB(0, 206, 209)
        PictureGraficoVendas(0).BackColor = RGB(0, 206, 209)
        LabelaAnoAtual.BackColor = RGB(0, 206, 209)
        LabelAnoAnterior.BackColor = RGB(0, 206, 209)
        lblJaneiroAtual.BackColor = RGB(0, 206, 209)
        lblJaneiroAnterior.BackColor = RGB(0, 206, 209)
        lblFevereiroAtual.BackColor = RGB(0, 206, 209)
        lblFevereiroAnterior.BackColor = RGB(0, 206, 209)
        lblMarcoAtual.BackColor = RGB(0, 206, 209)
        lblMarcoAnterior.BackColor = RGB(0, 206, 209)
        lblAbrilAtual.BackColor = RGB(0, 206, 209)
        lblAbrilAnterior.BackColor = RGB(0, 206, 209)
        lblMaioAtual.BackColor = RGB(0, 206, 209)
        lblMaioAnterior.BackColor = RGB(0, 206, 209)
        lblJunhoAtual.BackColor = RGB(0, 206, 209)
        lblJunhoAnterior.BackColor = RGB(0, 206, 209)
        lblJulhoAtual.BackColor = RGB(0, 206, 209)
        lblJulhoAnterior.BackColor = RGB(0, 206, 209)
        lblAgostoAtual.BackColor = RGB(0, 206, 209)
        lblAgostoAnterior.BackColor = RGB(0, 206, 209)
        lblSetembroatual.BackColor = RGB(0, 206, 209)
        lblSetembroAnterior.BackColor = RGB(0, 206, 209)
        lblOutubroAtual.BackColor = RGB(0, 206, 209)
        lblOutubroAnterior.BackColor = RGB(0, 206, 209)
        lblNovembroAtual.BackColor = RGB(0, 206, 209)
        lblNovembroAnterior.BackColor = RGB(0, 206, 209)
        lblDezembroAtual.BackColor = RGB(0, 206, 209)
        lblDezembroAnterior.BackColor = RGB(0, 206, 209)
        LblTotalAtual.BackColor = RGB(0, 206, 209)
        LblTotalAnterior.BackColor = RGB(0, 206, 209)
        'lblPercentualResultado.BackColor = RGB(0, 206, 209)
        
        LblVendasJaneiro.BackColor = RGB(0, 206, 209)
        LblVendasFevereiro.BackColor = RGB(0, 206, 209)
        LblVendasMarco.BackColor = RGB(0, 206, 209)
        LblVendasAbril.BackColor = RGB(0, 206, 209)
        LblVendasMaio.BackColor = RGB(0, 206, 209)
        LblVendasJunho.BackColor = RGB(0, 206, 209)
        LblVendasJulho.BackColor = RGB(0, 206, 209)
        LblVendasAgosto.BackColor = RGB(0, 206, 209)
        LblVendasSetembro.BackColor = RGB(0, 206, 209)
        LblVendasOutubro.BackColor = RGB(0, 206, 209)
        LblVendasNovembro.BackColor = RGB(0, 206, 209)
        LblVendasDezembro.BackColor = RGB(0, 206, 209)
        LblDespesasJaneiro.BackColor = RGB(0, 206, 209)
        LblDespesasFevereiro.BackColor = RGB(0, 206, 209)
        LblDespesasMarco.BackColor = RGB(0, 206, 209)
        LblDespesasAbril.BackColor = RGB(0, 206, 209)
        LblDespesasMaio.BackColor = RGB(0, 206, 209)
        LblDespesasJunho.BackColor = RGB(0, 206, 209)
        LblDespesasJulho.BackColor = RGB(0, 206, 209)
        LblDespesasAgosto.BackColor = RGB(0, 206, 209)
        LblDespesasSetembro.BackColor = RGB(0, 206, 209)
        LblDespesasOutubro.BackColor = RGB(0, 206, 209)
        LblDespesasNovembro.BackColor = RGB(0, 206, 209)
        LblDespesasDezembro.BackColor = RGB(0, 206, 209)
        
        LblDespesasPrevisaoJaneiro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoFevereiro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoMarco.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoAbril.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoMaio.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoJunho.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoJulho.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoAgosto.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoSetembro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoOutubro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoNovembro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoDezembro.BackColor = RGB(0, 206, 209)
        LblDespesasPrevisaoTotal.BackColor = RGB(0, 206, 209)
        
        LblResultadoJaneiro.BackColor = RGB(0, 206, 209)
        LblResultadoFevereiro.BackColor = RGB(0, 206, 209)
        LblResultadoMarco.BackColor = RGB(0, 206, 209)
        LblResultadoAbril.BackColor = RGB(0, 206, 209)
        LblResultadoMaio.BackColor = RGB(0, 206, 209)
        LblResultadoJunho.BackColor = RGB(0, 206, 209)
        LblResultadoJulho.BackColor = RGB(0, 206, 209)
        LblResultadoAgosto.BackColor = RGB(0, 206, 209)
        LblResultadoSetembro.BackColor = RGB(0, 206, 209)
        LblResultadoOutubro.BackColor = RGB(0, 206, 209)
        LblResultadoNovembro.BackColor = RGB(0, 206, 209)
        LblResultadoDezembro.BackColor = RGB(0, 206, 209)
        LblVendasTotal.BackColor = RGB(0, 206, 209)
        LblDespesasTotal.BackColor = RGB(0, 206, 209)
        LblResultadoFinal.BackColor = RGB(0, 206, 209)
        LabelaAnoAtualVendasDespesas.BackColor = RGB(0, 206, 209)
        
        
        For CountForButton = 1 To 12
            lblPercentual(CountForButton).BackColor = RGB(0, 206, 209)
        Next
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Painel do Empresario..."
        
                 S_CenterFormsSon HBSLoc, Me, 800
                 Me.Caption = VersaoWin
                 S_BackColor Me
                 Me.Top = 60
                 Show
       
                'Montar o calendário.
                With MonthViewContas
                       .Year = Year(Now)
                       .Month = Month(Now)
                       .Value = Date
                       .SetFocus
                End With
                SCoresTotais
                SCarregaDadosDia Date
                LabelaAnoAtual.Caption = Year(Date)
                LabelaAnoAtualVendasDespesas.Caption = Year(Date)
                LabelAnoAnterior.Caption = Year(Date) - 1
                SCarregaVendasMes
                
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
            
errGoForm_Load:
        S_EndOFMessage
End Sub


Private Sub SCarregaDadosDia(argDateIs As Date)
        On Error GoTo ErrorDadosDia

        Dim cnnPainelEmpresario As New ADODB.Connection
        Dim rstPainelEmpresario As New ADODB.Recordset
        Dim cmdPainelEmpresario As New ADODB.Command
       
        
        lblDataVendas.Caption = argDateIs
        LblTotalLocacao.Caption = "0,00"
        LblTotalRenovacao.Caption = "0,00"
        LblTotalManutencao.Caption = "0,00"
        LblTotalFuros.Caption = "0,00"
        LblTotalDeVendas.Caption = "0,00"
        LblEquipamentosLocados.Caption = "0"
        LblEquipamentosReLocados.Caption = "0"
        LblContasaPagar.Caption = "0,00"
        LblContasaReceber.Caption = "0,00"
        
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentos"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!TotalDeOrcamentos) Then LblTotalLocacao.Caption = !TotalDeOrcamentos
             End If
             LblTotalLocacao.Caption = Format(LblTotalLocacao.Caption, cMaskCurrency)
             .Close
        End With
        
               
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosRenovacao"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!TotalDeRenovacao) Then LblTotalRenovacao.Caption = !TotalDeRenovacao
             End If
             LblTotalRenovacao.Caption = Format(LblTotalRenovacao.Caption, cMaskCurrency)
             .Close
        End With
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosManutencao"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!TotalOrcamentosManutencao) Then LblTotalManutencao.Caption = !TotalOrcamentosManutencao
             End If
              LblTotalManutencao.Caption = Format(LblTotalManutencao.Caption, cMaskCurrency)
             .Close
        End With
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalDeOrcamentosFuros"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!TotalFuros) Then LblTotalFuros.Caption = !TotalFuros
             End If
             LblTotalFuros.Caption = Format(LblTotalFuros.Caption, cMaskCurrency)
             .Close
        End With
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalEquipamentosLocados"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!EquipamentosLocados) Then LblEquipamentosLocados.Caption = !EquipamentosLocados
             End If
             .Close
        End With
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalEquipamentosReLocados"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                     If Not IsNull(!EquipamentosReLocados) Then LblEquipamentosReLocados.Caption = !EquipamentosReLocados
             End If
             .Close
        End With
        
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_ContasaPagar"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                    LblContasaPagar.Caption = "0,00"
                    If Not IsNull(!ContasaPagar) Then LblContasaPagar.Caption = CDbl(LblContasaPagar.Caption) + !ContasaPagar
             End If
             LblContasaPagar.Caption = Format(LblContasaPagar.Caption, cMaskCurrency)
             .Close
        End With
          
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_ContasaReceber"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                    If Not IsNull(!ContasaReceber) Then LblContasaReceber.Caption = CDbl(LblContasaReceber.Caption) + !ContasaReceber
                    .MoveNext
             Else
                    LblContasaReceber.Caption = "0,00"
             End If
             LblContasaReceber.Caption = Format(LblContasaReceber.Caption, cMaskCurrency)
             .Close
        End With
        
        
        'Set cmdPainelEmpresario.ActiveConnection = CnnConexao
        '    cmdPainelEmpresario.CommandText = "SP_Return_PE_TotalVendas"
        'Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, , adCmdStoredProc)
        'With rstPainelEmpresario
        '     If .RecordCount > 0 Then
        '            If Not IsNull(!TotalDeVendas) Then LblTotalDeVendas.Caption = !TotalDeVendas
        '            .MoveNext
        '     Else
        '            LblTotalDeVendas.Caption = "0,00"
        '     End If
        ''     LblTotalDeVendas.Caption = Format(LblTotalDeVendas.Caption, cMaskCurrency)
        '     .Close
        'End With
        LblTotalDeVendas.Caption = Format(CDbl(LblTotalLocacao.Caption) + CDbl(LblTotalRenovacao.Caption) + CDbl(LblTotalManutencao.Caption) + CDbl(LblTotalFuros.Caption), cMaskCurrency)
        
        lblTicketMedio.Caption = Format(CDbl(LblTotalDeVendas.Caption) / (CDbl(LblEquipamentosLocados.Caption) + CDbl(LblEquipamentosReLocados.Caption)), cMaskCurrency)
        Set rstPainelEmpresario = Nothing
        Set cmdPainelEmpresario = Nothing
        
ErrorDadosDia:
        S_EndOFMessage
End Sub

Private Sub SCarregaVendasMes()
        Dim cnnVendasMes As New ADODB.Connection
        Dim rstVendasMes As New ADODB.Recordset
        Dim cmdVendasMes As New ADODB.Command
        Dim rstDespesasMes As New ADODB.Recordset
        Dim cmdDespesasMes  As New ADODB.Command
        Dim IncluirGrafico As String
        
        lblJaneiroAtual.Caption = "0,00"
        lblFevereiroAtual.Caption = "0,00"
        lblMarcoAtual.Caption = "0,00"
        lblAbrilAtual.Caption = "0,00"
        lblMaioAtual.Caption = "0,00"
        lblJunhoAtual.Caption = "0,00"
        lblJulhoAtual.Caption = "0,00"
        lblAgostoAtual.Caption = "0,00"
        lblSetembroatual.Caption = "0,00"
        lblOutubroAtual.Caption = "0,00"
        lblNovembroAtual.Caption = "0,00"
        lblDezembroAtual.Caption = "0,00"
        
        LblDespesasJaneiro.Caption = "0,00"
        LblDespesasFevereiro.Caption = "0,00"
        LblDespesasMarco.Caption = "0,00"
        LblDespesasAbril.Caption = "0,00"
        LblDespesasMaio.Caption = "0,00"
        LblDespesasJunho.Caption = "0,00"
        LblDespesasJulho.Caption = "0,00"
        LblDespesasAgosto.Caption = "0,00"
        LblDespesasSetembro.Caption = "0,00"
        LblDespesasOutubro.Caption = "0,00"
        LblDespesasNovembro.Caption = "0,00"
        LblDespesasDezembro.Caption = "0,00"
        
        LblDespesasPrevisaoJaneiro.Caption = "0,00"
        LblDespesasPrevisaoFevereiro.Caption = "0,00"
        LblDespesasPrevisaoMarco.Caption = "0,00"
        LblDespesasPrevisaoAbril.Caption = "0,00"
        LblDespesasPrevisaoMaio.Caption = "0,00"
        LblDespesasPrevisaoJunho.Caption = "0,00"
        LblDespesasPrevisaoJulho.Caption = "0,00"
        LblDespesasPrevisaoAgosto.Caption = "0,00"
        LblDespesasPrevisaoSetembro.Caption = "0,00"
        LblDespesasPrevisaoOutubro.Caption = "0,00"
        LblDespesasPrevisaoNovembro.Caption = "0,00"
        LblDespesasPrevisaoDezembro.Caption = "0,00"
        
        'Orçamentos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_VendasPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelaAnoAtual.Caption, "31/12/" & LabelaAnoAtual.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 2 Then lblFevereiroAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 3 Then lblMarcoAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 4 Then lblAbrilAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 5 Then lblMaioAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 6 Then lblJunhoAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 7 Then lblJulhoAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 8 Then lblAgostoAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 9 Then lblSetembroatual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 10 Then lblOutubroAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 11 Then lblNovembroAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                        If !Mes = 12 Then lblDezembroAtual.Caption = Format(!TotalMesOrcamentos, cMaskCurrency)
                         .MoveNext
                Loop
             End If
        End With
        
        'Manutenção
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_ManutencaoPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelaAnoAtual.Caption, "31/12/" & LabelaAnoAtual.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAtual.Caption = CDbl(lblJaneiroAtual.Caption) + !TotalMesManutencao
                        If !Mes = 2 Then lblFevereiroAtual.Caption = CDbl(lblFevereiroAtual.Caption) + !TotalMesManutencao
                        If !Mes = 3 Then lblMarcoAtual.Caption = CDbl(lblMarcoAtual.Caption) + !TotalMesManutencao
                        If !Mes = 4 Then lblAbrilAtual.Caption = CDbl(lblAbrilAtual.Caption) + !TotalMesManutencao
                        If !Mes = 5 Then lblMaioAtual.Caption = CDbl(lblMaioAtual.Caption) + !TotalMesManutencao
                        If !Mes = 6 Then lblJunhoAtual.Caption = CDbl(lblJunhoAtual.Caption) + !TotalMesManutencao
                        If !Mes = 7 Then lblJulhoAtual.Caption = CDbl(lblJulhoAtual.Caption) + !TotalMesManutencao
                        If !Mes = 8 Then lblAgostoAtual.Caption = CDbl(lblAgostoAtual.Caption) + !TotalMesManutencao
                        If !Mes = 9 Then lblSetembroatual.Caption = CDbl(lblSetembroatual.Caption) + !TotalMesManutencao
                        If !Mes = 10 Then lblOutubroAtual.Caption = CDbl(lblOutubroAtual.Caption) + !TotalMesManutencao
                        If !Mes = 11 Then lblNovembroAtual.Caption = CDbl(lblNovembroAtual.Caption) + !TotalMesManutencao
                        If !Mes = 12 Then lblDezembroAtual.Caption = CDbl(lblDezembroAtual.Caption) + !TotalMesManutencao
                         .MoveNext
                Loop
             End If
        End With
        
        
         'Furos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_FurosPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelaAnoAtual.Caption, "31/12/" & LabelaAnoAtual.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAtual.Caption = CDbl(lblJaneiroAtual.Caption) + !TotalMesFuros
                        If !Mes = 2 Then lblFevereiroAtual.Caption = CDbl(lblFevereiroAtual.Caption) + !TotalMesFuros
                        If !Mes = 3 Then lblMarcoAtual.Caption = CDbl(lblMarcoAtual.Caption) + !TotalMesFuros
                        If !Mes = 4 Then lblAbrilAtual.Caption = CDbl(lblAbrilAtual.Caption) + !TotalMesFuros
                        If !Mes = 5 Then lblMaioAtual.Caption = CDbl(lblMaioAtual.Caption) + !TotalMesFuros
                        If !Mes = 6 Then lblJunhoAtual.Caption = CDbl(lblJunhoAtual.Caption) + !TotalMesFuros
                        If !Mes = 7 Then lblJulhoAtual.Caption = CDbl(lblJulhoAtual.Caption) + !TotalMesFuros
                        If !Mes = 8 Then lblAgostoAtual.Caption = CDbl(lblAgostoAtual.Caption) + !TotalMesFuros
                        If !Mes = 9 Then lblSetembroatual.Caption = CDbl(lblSetembroatual.Caption) + !TotalMesFuros
                        If !Mes = 10 Then lblOutubroAtual.Caption = CDbl(lblOutubroAtual.Caption) + !TotalMesFuros
                        If !Mes = 11 Then lblNovembroAtual.Caption = CDbl(lblNovembroAtual.Caption) + !TotalMesFuros
                        If !Mes = 12 Then lblDezembroAtual.Caption = CDbl(lblDezembroAtual.Caption) + !TotalMesFuros
                         .MoveNext
                Loop
             End If
             lblJaneiroAtual.Caption = Format(lblJaneiroAtual.Caption, cMaskCurrency): LblVendasJaneiro.Caption = lblJaneiroAtual.Caption
             lblFevereiroAtual.Caption = Format(lblFevereiroAtual.Caption, cMaskCurrency): LblVendasFevereiro.Caption = lblFevereiroAtual.Caption
             lblMarcoAtual.Caption = Format(lblMarcoAtual.Caption, cMaskCurrency): LblVendasMarco.Caption = lblMarcoAtual.Caption
             lblAbrilAtual.Caption = Format(lblAbrilAtual.Caption, cMaskCurrency): LblVendasAbril.Caption = lblAbrilAtual.Caption
             lblMaioAtual.Caption = Format(lblMaioAtual.Caption, cMaskCurrency): LblVendasMaio.Caption = lblMaioAtual.Caption
             lblJunhoAtual.Caption = Format(lblJunhoAtual.Caption, cMaskCurrency): LblVendasJunho.Caption = lblJunhoAtual.Caption
             lblJulhoAtual.Caption = Format(lblJulhoAtual.Caption, cMaskCurrency): LblVendasJulho.Caption = lblJulhoAtual.Caption
             lblAgostoAtual.Caption = Format(lblAgostoAtual.Caption, cMaskCurrency): LblVendasAgosto.Caption = lblAgostoAtual.Caption
             lblSetembroatual.Caption = Format(lblSetembroatual.Caption, cMaskCurrency): LblVendasSetembro.Caption = lblSetembroatual.Caption
             lblOutubroAtual.Caption = Format(lblOutubroAtual.Caption, cMaskCurrency): LblVendasOutubro.Caption = lblOutubroAtual.Caption
             lblNovembroAtual.Caption = Format(lblNovembroAtual.Caption, cMaskCurrency): LblVendasNovembro.Caption = lblNovembroAtual.Caption
             lblDezembroAtual.Caption = Format(lblDezembroAtual.Caption, cMaskCurrency): LblVendasDezembro.Caption = lblDezembroAtual.Caption
             
             LblTotalAtual.Caption = Format(CDbl(lblJaneiroAtual.Caption) + CDbl(lblFevereiroAtual.Caption) + CDbl(lblMarcoAtual.Caption) + CDbl(lblAbrilAtual.Caption) + CDbl(lblMaioAtual.Caption) + CDbl(lblJunhoAtual.Caption) + CDbl(lblJulhoAtual.Caption) + CDbl(lblAgostoAtual.Caption) + CDbl(lblSetembroatual.Caption) + CDbl(lblOutubroAtual.Caption) + CDbl(lblNovembroAtual.Caption) + CDbl(lblDezembroAtual.Caption), cMaskCurrency)
             LblVendasTotal.Caption = LblTotalAtual.Caption
        End With
        
        
        'Despesas
        Set cmdDespesasMes.ActiveConnection = CnnConexao
            cmdDespesasMes.CommandText = "SP_Return_PE_DespesasPorMes"
        Set rstDespesasMes = cmdDespesasMes.Execute(, Array("01/01/" & LabelaAnoAtual.Caption, "31/12/" & LabelaAnoAtual.Caption), adCmdStoredProc)
        With rstDespesasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then LblDespesasJaneiro.Caption = CDbl(LblDespesasJaneiro.Caption) + !TotalMesDespesas
                        If !Mes = 2 Then LblDespesasFevereiro.Caption = CDbl(LblDespesasFevereiro.Caption) + !TotalMesDespesas
                        If !Mes = 3 Then LblDespesasMarco.Caption = CDbl(LblDespesasMarco.Caption) + !TotalMesDespesas
                        If !Mes = 4 Then LblDespesasAbril.Caption = CDbl(LblDespesasAbril.Caption) + !TotalMesDespesas
                        If !Mes = 5 Then LblDespesasMaio.Caption = CDbl(LblDespesasMaio.Caption) + !TotalMesDespesas
                        If !Mes = 6 Then LblDespesasJunho.Caption = CDbl(LblDespesasJunho.Caption) + !TotalMesDespesas
                        If !Mes = 7 Then LblDespesasJulho.Caption = CDbl(LblDespesasJulho.Caption) + !TotalMesDespesas
                        If !Mes = 8 Then LblDespesasAgosto.Caption = CDbl(LblDespesasAgosto.Caption) + !TotalMesDespesas
                        If !Mes = 9 Then LblDespesasSetembro.Caption = CDbl(LblDespesasSetembro.Caption) + !TotalMesDespesas
                        If !Mes = 10 Then LblDespesasOutubro.Caption = CDbl(LblDespesasOutubro.Caption) + !TotalMesDespesas
                        If !Mes = 11 Then LblDespesasNovembro.Caption = CDbl(LblDespesasNovembro.Caption) + !TotalMesDespesas
                        If !Mes = 12 Then LblDespesasDezembro.Caption = CDbl(LblDespesasDezembro.Caption) + !TotalMesDespesas
                         .MoveNext
                Loop
             End If
             LblDespesasJaneiro.Caption = Format(LblDespesasJaneiro.Caption, cMaskCurrency)
             LblDespesasFevereiro.Caption = Format(LblDespesasFevereiro.Caption, cMaskCurrency)
             LblDespesasMarco.Caption = Format(LblDespesasMarco.Caption, cMaskCurrency)
             LblDespesasAbril.Caption = Format(LblDespesasAbril.Caption, cMaskCurrency)
             LblDespesasMaio.Caption = Format(LblDespesasMaio.Caption, cMaskCurrency)
             LblDespesasJunho.Caption = Format(LblDespesasJunho.Caption, cMaskCurrency)
             LblDespesasJulho.Caption = Format(LblDespesasJulho.Caption, cMaskCurrency)
             LblDespesasAgosto.Caption = Format(LblDespesasAgosto.Caption, cMaskCurrency)
             LblDespesasSetembro.Caption = Format(LblDespesasSetembro.Caption, cMaskCurrency)
             LblDespesasOutubro.Caption = Format(LblDespesasOutubro.Caption, cMaskCurrency)
             LblDespesasNovembro.Caption = Format(LblDespesasNovembro.Caption, cMaskCurrency)
             LblDespesasDezembro.Caption = Format(LblDespesasDezembro.Caption, cMaskCurrency)
             
             LblDespesasTotal.Caption = Format(CDbl(LblDespesasJaneiro.Caption) + CDbl(LblDespesasFevereiro.Caption) + CDbl(LblDespesasMarco.Caption) + CDbl(LblDespesasAbril.Caption) + CDbl(LblDespesasMaio.Caption) + CDbl(LblDespesasJunho.Caption) + CDbl(LblDespesasJulho.Caption) + CDbl(LblDespesasAgosto.Caption) + CDbl(LblDespesasSetembro.Caption) + CDbl(LblDespesasOutubro.Caption) + CDbl(LblDespesasNovembro.Caption) + CDbl(LblDespesasDezembro.Caption), cMaskCurrency)
        End With
        
         
        'Previsao de Despesas
        Set cmdDespesasMes.ActiveConnection = CnnConexao
            cmdDespesasMes.CommandText = "SP_Return_PE_DespesasPrevisaoPorMes"
        Set rstDespesasMes = cmdDespesasMes.Execute(, Array("01/01/" & LabelaAnoAtual.Caption, "31/12/" & LabelaAnoAtual.Caption), adCmdStoredProc)
        With rstDespesasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then LblDespesasPrevisaoJaneiro.Caption = CDbl(LblDespesasPrevisaoJaneiro.Caption) + !TotalMesDespesas
                        If !Mes = 2 Then LblDespesasPrevisaoFevereiro.Caption = CDbl(LblDespesasPrevisaoFevereiro.Caption) + !TotalMesDespesas
                        If !Mes = 3 Then LblDespesasPrevisaoMarco.Caption = CDbl(LblDespesasPrevisaoMarco.Caption) + !TotalMesDespesas
                        If !Mes = 4 Then LblDespesasPrevisaoAbril.Caption = CDbl(LblDespesasPrevisaoAbril.Caption) + !TotalMesDespesas
                        If !Mes = 5 Then LblDespesasPrevisaoMaio.Caption = CDbl(LblDespesasPrevisaoMaio.Caption) + !TotalMesDespesas
                        If !Mes = 6 Then LblDespesasPrevisaoJunho.Caption = CDbl(LblDespesasPrevisaoJunho.Caption) + !TotalMesDespesas
                        If !Mes = 7 Then LblDespesasPrevisaoJulho.Caption = CDbl(LblDespesasPrevisaoJulho.Caption) + !TotalMesDespesas
                        If !Mes = 8 Then LblDespesasPrevisaoAgosto.Caption = CDbl(LblDespesasPrevisaoAgosto.Caption) + !TotalMesDespesas
                        If !Mes = 9 Then LblDespesasPrevisaoSetembro.Caption = CDbl(LblDespesasPrevisaoSetembro.Caption) + !TotalMesDespesas
                        If !Mes = 10 Then LblDespesasPrevisaoOutubro.Caption = CDbl(LblDespesasPrevisaoOutubro.Caption) + !TotalMesDespesas
                        If !Mes = 11 Then LblDespesasPrevisaoNovembro.Caption = CDbl(LblDespesasPrevisaoNovembro.Caption) + !TotalMesDespesas
                        If !Mes = 12 Then LblDespesasPrevisaoDezembro.Caption = CDbl(LblDespesasPrevisaoDezembro.Caption) + !TotalMesDespesas
                         .MoveNext
                Loop
             End If
             LblDespesasPrevisaoJaneiro.Caption = Format(LblDespesasPrevisaoJaneiro.Caption, cMaskCurrency)
             LblDespesasPrevisaoFevereiro.Caption = Format(LblDespesasPrevisaoFevereiro.Caption, cMaskCurrency)
             LblDespesasPrevisaoMarco.Caption = Format(LblDespesasPrevisaoMarco.Caption, cMaskCurrency)
             LblDespesasPrevisaoAbril.Caption = Format(LblDespesasPrevisaoAbril.Caption, cMaskCurrency)
             LblDespesasPrevisaoMaio.Caption = Format(LblDespesasPrevisaoMaio.Caption, cMaskCurrency)
             LblDespesasPrevisaoJunho.Caption = Format(LblDespesasPrevisaoJunho.Caption, cMaskCurrency)
             LblDespesasPrevisaoJulho.Caption = Format(LblDespesasPrevisaoJulho.Caption, cMaskCurrency)
             LblDespesasPrevisaoAgosto.Caption = Format(LblDespesasPrevisaoAgosto.Caption, cMaskCurrency)
             LblDespesasPrevisaoSetembro.Caption = Format(LblDespesasPrevisaoSetembro.Caption, cMaskCurrency)
             LblDespesasPrevisaoOutubro.Caption = Format(LblDespesasPrevisaoOutubro.Caption, cMaskCurrency)
             LblDespesasPrevisaoNovembro.Caption = Format(LblDespesasPrevisaoNovembro.Caption, cMaskCurrency)
             LblDespesasPrevisaoDezembro.Caption = Format(LblDespesasPrevisaoDezembro.Caption, cMaskCurrency)
             
             LblDespesasPrevisaoTotal.Caption = Format(CDbl(LblDespesasPrevisaoJaneiro.Caption) + CDbl(LblDespesasPrevisaoFevereiro.Caption) + CDbl(LblDespesasPrevisaoMarco.Caption) + CDbl(LblDespesasPrevisaoAbril.Caption) + CDbl(LblDespesasPrevisaoMaio.Caption) + CDbl(LblDespesasPrevisaoJunho.Caption) + CDbl(LblDespesasPrevisaoJulho.Caption) + CDbl(LblDespesasPrevisaoAgosto.Caption) + CDbl(LblDespesasPrevisaoSetembro.Caption) + CDbl(LblDespesasPrevisaoOutubro.Caption) + CDbl(LblDespesasPrevisaoNovembro.Caption) + CDbl(LblDespesasPrevisaoDezembro.Caption), cMaskCurrency)
        End With
        
        LblResultadoJaneiro.Caption = Format(CDbl(LblVendasJaneiro.Caption) - CDbl(LblDespesasJaneiro.Caption), cMaskCurrency)
        LblResultadoJaneiro.ForeColor = IIf(CDbl(LblDespesasJaneiro.Caption) > CDbl(LblVendasJaneiro.Caption), vbRed, vbWhite)
        LblResultadoFevereiro.Caption = Format(CDbl(LblVendasFevereiro.Caption) - CDbl(LblDespesasFevereiro.Caption), cMaskCurrency)
        LblResultadoFevereiro.ForeColor = IIf(CDbl(LblDespesasFevereiro.Caption) > CDbl(LblVendasFevereiro.Caption), vbRed, vbWhite)
        LblResultadoMarco.Caption = Format(CDbl(LblVendasMarco.Caption) - CDbl(LblDespesasMarco.Caption), cMaskCurrency)
        LblResultadoMarco.ForeColor = IIf(CDbl(LblDespesasMarco.Caption) > CDbl(LblVendasMarco.Caption), vbRed, vbWhite)
        LblResultadoAbril.Caption = Format(CDbl(LblVendasAbril.Caption) - CDbl(LblDespesasAbril.Caption), cMaskCurrency)
        LblResultadoAbril.ForeColor = IIf(CDbl(LblDespesasAbril.Caption) > CDbl(LblVendasAbril.Caption), vbRed, vbWhite)
        LblResultadoMaio.Caption = Format(CDbl(LblVendasMaio.Caption) - CDbl(LblDespesasMaio.Caption), cMaskCurrency)
        LblResultadoMaio.ForeColor = IIf(CDbl(LblDespesasMaio.Caption) > CDbl(LblVendasMaio.Caption), vbRed, vbWhite)
        LblResultadoJunho.Caption = Format(CDbl(LblVendasJunho.Caption) - CDbl(LblDespesasJunho.Caption), cMaskCurrency)
        LblResultadoJunho.ForeColor = IIf(CDbl(LblDespesasJunho.Caption) > CDbl(LblVendasJunho.Caption), vbRed, vbWhite)
        LblResultadoJulho.Caption = Format(CDbl(LblVendasJulho.Caption) - CDbl(LblDespesasJulho.Caption), cMaskCurrency)
        LblResultadoJulho.ForeColor = IIf(CDbl(LblDespesasJulho.Caption) > CDbl(LblVendasJulho.Caption), vbRed, vbWhite)
        LblResultadoAgosto.Caption = Format(CDbl(LblVendasAgosto.Caption) - CDbl(LblDespesasAgosto.Caption), cMaskCurrency)
        LblResultadoAgosto.ForeColor = IIf(CDbl(LblDespesasAgosto.Caption) > CDbl(LblVendasAgosto.Caption), vbRed, vbWhite)
        LblResultadoSetembro.Caption = Format(CDbl(LblVendasSetembro.Caption) - CDbl(LblDespesasSetembro.Caption), cMaskCurrency)
        LblResultadoSetembro.ForeColor = IIf(CDbl(LblDespesasSetembro.Caption) > CDbl(LblVendasSetembro.Caption), vbRed, vbWhite)
        LblResultadoOutubro.Caption = Format(CDbl(LblVendasOutubro.Caption) - CDbl(LblDespesasOutubro.Caption), cMaskCurrency)
        LblResultadoOutubro.ForeColor = IIf(CDbl(LblDespesasOutubro.Caption) > CDbl(LblVendasOutubro.Caption), vbRed, vbWhite)
        LblResultadoNovembro.Caption = Format(CDbl(LblVendasNovembro.Caption) - CDbl(LblDespesasNovembro.Caption), cMaskCurrency)
        LblResultadoNovembro.ForeColor = IIf(CDbl(LblDespesasNovembro.Caption) > CDbl(LblVendasNovembro.Caption), vbRed, vbWhite)
        LblResultadoDezembro.Caption = Format(CDbl(LblVendasDezembro.Caption) - CDbl(LblDespesasDezembro.Caption), cMaskCurrency)
        LblResultadoDezembro.ForeColor = IIf(CDbl(LblDespesasDezembro.Caption) > CDbl(LblVendasDezembro.Caption), vbRed, vbWhite)
        LblResultadoFinal.Caption = Format(CDbl(LblVendasTotal.Caption) - CDbl(LblDespesasTotal.Caption), cMaskCurrency)
        LblResultadoFinal.ForeColor = IIf(CDbl(LblDespesasTotal.Caption) > CDbl(LblVendasTotal.Caption), vbRed, vbWhite)
        
        
        lblJaneiroAnterior.Caption = "0,00"
        lblFevereiroAnterior.Caption = "0,00"
        lblMarcoAnterior.Caption = "0,00"
        lblAbrilAnterior.Caption = "0,00"
        lblMaioAnterior.Caption = "0,00"
        lblJunhoAnterior.Caption = "0,00"
        lblJulhoAnterior.Caption = "0,00"
        lblAgostoAnterior.Caption = "0,00"
        lblSetembroAnterior.Caption = "0,00"
        lblOutubroAnterior.Caption = "0,00"
        lblNovembroAnterior.Caption = "0,00"
        lblDezembroAnterior.Caption = "0,00"
        
        'Vendas do Ano Anterior
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_VendasPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelAnoAnterior.Caption, "31/12/" & LabelAnoAnterior.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblJaneiroAtual.Caption), CDbl(lblJaneiroAnterior.Caption), 1
                        If !Mes = 2 Then lblFevereiroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblFevereiroAtual.Caption), CDbl(lblFevereiroAnterior.Caption), 2
                        If !Mes = 3 Then lblMarcoAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblMarcoAtual.Caption), CDbl(lblMarcoAnterior.Caption), 3
                        If !Mes = 4 Then lblAbrilAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblAbrilAtual.Caption), CDbl(lblAbrilAnterior.Caption), 4
                        If !Mes = 5 Then lblMaioAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblMaioAtual.Caption), CDbl(lblMaioAnterior.Caption), 5
                        If !Mes = 6 Then lblJunhoAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblJunhoAtual.Caption), CDbl(lblJunhoAnterior.Caption), 6
                        If !Mes = 7 Then lblJulhoAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblJulhoAtual.Caption), CDbl(lblJulhoAnterior.Caption), 7
                        If !Mes = 8 Then lblAgostoAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblAgostoAtual.Caption), CDbl(lblAgostoAnterior.Caption), 8
                        If !Mes = 9 Then lblSetembroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblSetembroatual.Caption), CDbl(lblSetembroAnterior.Caption), 9
                        If !Mes = 10 Then lblOutubroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblOutubroAtual.Caption), CDbl(lblOutubroAnterior.Caption), 10
                        If !Mes = 11 Then lblNovembroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblNovembroAtual.Caption), CDbl(lblNovembroAnterior.Caption), 11
                        If !Mes = 12 Then lblDezembroAnterior.Caption = Format(!TotalMesOrcamentos, cMaskCurrency): ScalculaPercentual CDbl(lblDezembroAtual.Caption), CDbl(lblDezembroAnterior.Caption), 12
                         .MoveNext
                Loop
              End If
        End With
        
        
           'Manutenção
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_ManutencaoPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelAnoAnterior.Caption, "31/12/" & LabelAnoAnterior.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAnterior.Caption = CDbl(lblJaneiroAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 2 Then lblFevereiroAnterior.Caption = CDbl(lblFevereiroAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 3 Then lblMarcoAnterior.Caption = CDbl(lblMarcoAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 4 Then lblAbrilAnterior.Caption = CDbl(lblAbrilAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 5 Then lblMaioAnterior.Caption = CDbl(lblMaioAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 6 Then lblJunhoAnterior.Caption = CDbl(lblJunhoAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 7 Then lblJulhoAnterior.Caption = CDbl(lblJulhoAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 8 Then lblAgostoAnterior.Caption = CDbl(lblAgostoAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 9 Then lblSetembroAnterior.Caption = CDbl(lblSetembroAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 10 Then lblOutubroAnterior.Caption = CDbl(lblOutubroAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 11 Then lblNovembroAnterior.Caption = CDbl(lblNovembroAnterior.Caption) + !TotalMesManutencao
                        If !Mes = 12 Then lblDezembroAnterior.Caption = CDbl(lblDezembroAnterior.Caption) + !TotalMesManutencao
                         .MoveNext
                Loop
             End If
             
        End With
        
        
         'Furos
        Set cmdVendasMes.ActiveConnection = CnnConexao
            cmdVendasMes.CommandText = "SP_Return_PE_FurosPorMes"
        Set rstVendasMes = cmdVendasMes.Execute(, Array("01/01/" & LabelAnoAnterior.Caption, "31/12/" & LabelAnoAnterior.Caption), adCmdStoredProc)
        With rstVendasMes
             If .RecordCount > 0 Then
                Do While Not .EOF
                        If !Mes = 1 Then lblJaneiroAnterior.Caption = CDbl(lblJaneiroAnterior.Caption) + !TotalMesFuros
                        If !Mes = 2 Then lblFevereiroAnterior.Caption = CDbl(lblFevereiroAnterior.Caption) + !TotalMesFuros
                        If !Mes = 3 Then lblMarcoAnterior.Caption = CDbl(lblMarcoAnterior.Caption) + !TotalMesFuros
                        If !Mes = 4 Then lblAbrilAnterior.Caption = CDbl(lblAbrilAnterior.Caption) + !TotalMesFuros
                        If !Mes = 5 Then lblMaioAnterior.Caption = CDbl(lblMaioAnterior.Caption) + !TotalMesFuros
                        If !Mes = 6 Then lblJunhoAnterior.Caption = CDbl(lblJunhoAnterior.Caption) + !TotalMesFuros
                        If !Mes = 7 Then lblJulhoAnterior.Caption = CDbl(lblJulhoAnterior.Caption) + !TotalMesFuros
                        If !Mes = 8 Then lblAgostoAnterior.Caption = CDbl(lblAgostoAnterior.Caption) + !TotalMesFuros
                        If !Mes = 9 Then lblSetembroAnterior.Caption = CDbl(lblSetembroAnterior.Caption) + !TotalMesFuros
                        If !Mes = 10 Then lblOutubroAnterior.Caption = CDbl(lblOutubroAnterior.Caption) + !TotalMesFuros
                        If !Mes = 11 Then lblNovembroAnterior.Caption = CDbl(lblNovembroAnterior.Caption) + !TotalMesFuros
                        If !Mes = 12 Then lblDezembroAnterior.Caption = CDbl(lblDezembroAnterior.Caption) + !TotalMesFuros
                         .MoveNext
                Loop
             End If
         End With
         lblJaneiroAnterior.Caption = Format(lblJaneiroAnterior.Caption, cMaskCurrency)
         lblFevereiroAnterior.Caption = Format(lblFevereiroAnterior.Caption, cMaskCurrency)
         lblMarcoAnterior.Caption = Format(lblMarcoAnterior.Caption, cMaskCurrency)
         lblAbrilAnterior.Caption = Format(lblAbrilAnterior.Caption, cMaskCurrency)
         lblMaioAnterior.Caption = Format(lblMaioAnterior.Caption, cMaskCurrency)
         lblJunhoAnterior.Caption = Format(lblJunhoAnterior.Caption, cMaskCurrency)
         lblJulhoAnterior.Caption = Format(lblJulhoAnterior.Caption, cMaskCurrency)
         lblAgostoAnterior.Caption = Format(lblAgostoAnterior.Caption, cMaskCurrency)
         lblSetembroAnterior.Caption = Format(lblSetembroAnterior.Caption, cMaskCurrency)
         lblOutubroAnterior.Caption = Format(lblOutubroAnterior.Caption, cMaskCurrency)
         lblNovembroAnterior.Caption = Format(lblNovembroAnterior.Caption, cMaskCurrency)
         lblDezembroAnterior.Caption = Format(lblDezembroAnterior.Caption, cMaskCurrency)
        
         LblTotalAnterior.Caption = Format(CDbl(lblJaneiroAnterior.Caption) + CDbl(lblFevereiroAnterior.Caption) + CDbl(lblMarcoAnterior.Caption) + CDbl(lblAbrilAnterior.Caption) + CDbl(lblMaioAnterior.Caption) + CDbl(lblJunhoAnterior.Caption) + CDbl(lblJulhoAnterior.Caption) + CDbl(lblAgostoAnterior.Caption) + CDbl(lblSetembroAnterior.Caption) + CDbl(lblOutubroAnterior.Caption) + CDbl(lblNovembroAnterior.Caption) + CDbl(lblDezembroAnterior.Caption), cMaskCurrency)
        
        
        S_EndOFMessage
        
End Sub

Private Sub ScalculaPercentual(Valor1 As Double, valor2 As Double, Mes As Integer)

        If Valor1 > valor2 Then
               SetaCima(Mes).Visible = True
        Else
               SetaBaixo(Mes).Visible = True
        End If
        If Valor1 = 0 Or valor2 = 0 Then
           lblPercentual(Mes).Caption = "100 "
        Else
                If Valor1 > valor2 Then
                        SetaCima(Mes).Visible = True
                 Else
                        SetaBaixo(Mes).Visible = True
                 End If
                   ' lblPercentual(Seta).Caption = Format(((CDbl(lblFevereiroAtual.Caption) / CDbl(lblFevereiroAnterior.Caption) - 1) * 100), cMaskCurrency)
                    lblPercentual(Mes).Caption = Format(((Valor1 / valor2) - 1) * 100, cMaskCurrency)
        End If
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 1: SToExit
               Case 0: SCarregaDadosDia Date
        End Select
End Sub

Private Sub MonthViewContas_DateClick(ByVal DateClicked As Date)
          Let DataAtual = DateClicked
          SCarregaDadosDia DateClicked
          LabelaAnoAtual.Caption = Year(DateClicked)
          LabelAnoAnterior.Caption = Year(DateClicked) - 1
End Sub

Private Sub MonthViewContas_GetDayBold(ByVal StartDate As Date, ByVal Count As Integer, State() As Boolean)
          Dim rstMarcarData As New ADODB.Recordset
          Dim SqlViewMarcarData As String
          
          S_Message "Marcar as data que tenham Lançamentos"
                    Let SqlViewMarcarData = "SELECT DISTINCT Vendas_Orcamentos.DataInicioContrato From Vendas_Orcamentos " & _
                                                       "WHERE Vendas_Orcamentos.FlagExclusao=False "
                    rstMarcarData.Open SqlViewMarcarData, CnnConexao, adOpenKeyset, adCmdTable
                    With rstMarcarData
                           If .RecordCount = 0 Then GoTo GoMontViewContas
                           Do While Not .EOF
                                    On Error Resume Next
                                    If (!DataCadastro - StartDate) >= 1 Then
                                       State(!DataCadastro - StartDate) = True
                                    End If
                                    On Error GoTo 0
                                    
                                    .MoveNext
                           Loop
                           .Close
                    End With
                    Set rstMarcarData = Nothing
                         
GoMontViewContas:
               S_EndOFMessage
End Sub

Private Sub MonthViewContas_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             With MonthViewContas
                    Let DataAtual = .Value
                    SCarregaDadosDia .Value
                    'SGrades .Value, 2, OptionButtonCalendario(0).Value
             End With
          End If
End Sub


