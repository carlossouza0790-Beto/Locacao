VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{44050649-9E02-4549-8BA0-5144DE786F4D}#1.0#0"; "FusionCharts.ocx"
Begin VB.Form EventoPaineldoEmpresarioNew 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   8640
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   17550
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8640
   ScaleWidth      =   17550
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FramePainelAnalise 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   17535
      Begin VB.Frame FrameGraficos 
         Height          =   3975
         Left            =   360
         TabIndex        =   1
         Top             =   720
         Width           =   16575
         Begin FusionChartsForVB.FusionCharts FCgraficos 
            Height          =   4215
            Left            =   120
            TabIndex        =   2
            Top             =   120
            Width           =   16575
            _ExtentX        =   29236
            _ExtentY        =   7435
            ChartHeight     =   192,778
            ChartWidth      =   995,862
            ChartXMLFile    =   ""
            renderedFrom    =   "dtime"
            BGColor         =   ""
         End
      End
      Begin MSComCtl2.MonthView MonthViewContas 
         Height          =   3960
         Left            =   240
         TabIndex        =   23
         Top             =   840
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
         StartOfWeek     =   271253505
         TitleForeColor  =   8388608
         TrailingForeColor=   12632064
         CurrentDate     =   38610
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   13920
         TabIndex        =   24
         ToolTipText     =   "Sair do Painel do Empresario"
         Top             =   7920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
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
         Picture         =   "Eventos_PainelDoEmpresarioNew.frx":0000
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   12360
         TabIndex        =   25
         ToolTipText     =   "Atualizar Informações"
         Top             =   7920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         Caption         =   "Atualizar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PainelDoEmpresarioNew.frx":015F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   10920
         TabIndex        =   26
         ToolTipText     =   "Gráficos"
         Top             =   7920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         Caption         =   "Graficos"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PainelDoEmpresarioNew.frx":57309
         BackColor       =   14215660
      End
      Begin VB.Frame Frame1 
         Height          =   4095
         Left            =   9000
         TabIndex        =   3
         Top             =   720
         Width           =   8295
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Equip. Locados:"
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
            Left            =   4275
            TabIndex        =   22
            Top             =   1200
            Width           =   1695
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total de Renovações"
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
            Index           =   4
            Left            =   180
            TabIndex        =   21
            Top             =   1680
            Width           =   2250
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Contas a Receber:"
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
            Index           =   8
            Left            =   4275
            TabIndex        =   20
            Top             =   2640
            Width           =   1950
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Geral:"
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
            Index           =   12
            Left            =   180
            TabIndex        =   19
            Top             =   3240
            Width           =   1245
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Contas a Pagar:"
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
            Index           =   13
            Left            =   4275
            TabIndex        =   18
            Top             =   2160
            Width           =   1680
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
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   3000
            TabIndex        =   17
            Top             =   360
            Width           =   2175
         End
         Begin VB.Label LblTotalRenovacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   2640
            TabIndex        =   16
            Top             =   1680
            Width           =   1455
         End
         Begin VB.Label LblContasaReceber 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   6360
            TabIndex        =   15
            Top             =   2640
            Width           =   1455
         End
         Begin VB.Label LblContasaPagar 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   6360
            TabIndex        =   14
            Top             =   2160
            Width           =   1455
         End
         Begin VB.Label LblEquipamentosLocados 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   6360
            TabIndex        =   13
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label LblTotalDeVendas 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   2640
            TabIndex        =   12
            Top             =   3240
            Width           =   1455
         End
         Begin VB.Label LblTotalLocacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   2640
            TabIndex        =   11
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label LabelFinancas 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total de Locações:"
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
            Index           =   10
            Left            =   180
            TabIndex        =   10
            Top             =   1200
            Width           =   2010
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Equip. Realocados:"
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
            Index           =   9
            Left            =   4275
            TabIndex        =   9
            Top             =   1680
            Width           =   2070
         End
         Begin VB.Label LblEquipamentosReLocados 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   6360
            TabIndex        =   8
            Top             =   1680
            Width           =   1455
         End
         Begin VB.Label LblTotalFuros 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   2640
            TabIndex        =   7
            Top             =   2640
            Width           =   1455
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total de Furos:"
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
            Index           =   11
            Left            =   180
            TabIndex        =   6
            Top             =   2640
            Width           =   1590
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   8280
            Y1              =   960
            Y2              =   960
         End
         Begin VB.Label LabelFinancas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            Caption         =   "Total de Manutenções:"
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
            Index           =   49
            Left            =   180
            TabIndex        =   5
            Top             =   2160
            Width           =   2370
         End
         Begin VB.Label LblTotalManutencao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0C0C0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   2640
            TabIndex        =   4
            Top             =   2160
            Width           =   1455
         End
         Begin VB.Line Line2 
            X1              =   0
            X2              =   8280
            Y1              =   3120
            Y2              =   3120
         End
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   2895
         Left            =   0
         TabIndex        =   28
         Top             =   4920
         Width           =   17325
         _ExtentX        =   30559
         _ExtentY        =   5106
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         ForeColor       =   16711680
         TabCaption(0)   =   "Vendas Mensais"
         TabPicture(0)   =   "Eventos_PainelDoEmpresarioNew.frx":57486
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "PictureGraficoVendas(11)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Vendas X Despesas"
         TabPicture(1)   =   "Eventos_PainelDoEmpresarioNew.frx":574A2
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "PictureGraficoVendas(0)"
         Tab(1).ControlCount=   1
         Begin VB.PictureBox PictureGraficoVendas 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            FillColor       =   &H000000FF&
            ForeColor       =   &H80000008&
            Height          =   2295
            Index           =   11
            Left            =   120
            ScaleHeight     =   151
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   1135
            TabIndex        =   86
            Top             =   480
            Width           =   17055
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   15240
               TabIndex        =   164
               Top             =   1320
               Width           =   1695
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   15240
               TabIndex        =   163
               Top             =   480
               Width           =   1695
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   6
               Left            =   16320
               TabIndex        =   162
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   5
               Left            =   16320
               TabIndex        =   161
               Top             =   240
               Width           =   555
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   12
               Left            =   13920
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":574BE
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   11
               Left            =   12720
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":577C8
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   10
               Left            =   11520
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":57AD2
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   9
               Left            =   10320
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":57DDC
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   8
               Left            =   9120
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":580E6
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   7
               Left            =   7920
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":583F0
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   6
               Left            =   6720
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":586FA
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   0
               Left            =   13920
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":58A04
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   11
               Left            =   12720
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":58D0E
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   10
               Left            =   11520
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":59018
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   9
               Left            =   10320
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":59322
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   8
               Left            =   9120
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5962C
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   7
               Left            =   7920
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":59936
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   6
               Left            =   6720
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":59C40
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   5
               Left            =   5520
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":59F4A
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   5
               Left            =   5520
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5A254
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   12
               Left            =   14280
               TabIndex        =   160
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
               Index           =   48
               Left            =   15000
               TabIndex        =   159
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
               Left            =   13800
               TabIndex        =   158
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
               TabIndex        =   157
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
               TabIndex        =   156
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
               Index           =   44
               Left            =   12600
               TabIndex        =   155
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   11
               Left            =   13080
               TabIndex        =   154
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   10
               Left            =   11880
               TabIndex        =   153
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   9
               Left            =   10680
               TabIndex        =   152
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   8
               Left            =   9480
               TabIndex        =   151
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   7
               Left            =   8280
               TabIndex        =   150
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
               Index           =   43
               Left            =   7800
               TabIndex        =   149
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
               TabIndex        =   148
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
               Index           =   41
               Left            =   10200
               TabIndex        =   147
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   6
               Left            =   7080
               TabIndex        =   146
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
               TabIndex        =   145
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   5
               Left            =   5880
               TabIndex        =   144
               Top             =   1800
               Width           =   735
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   4
               Left            =   4320
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5A55E
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   4
               Left            =   4320
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5A868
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
               Index           =   39
               Left            =   5400
               TabIndex        =   143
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   4
               Left            =   4680
               TabIndex        =   142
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
               Index           =   38
               Left            =   4200
               TabIndex        =   141
               Top             =   1800
               Width           =   210
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   3
               Left            =   3120
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5AB72
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   3
               Left            =   3120
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5AE7C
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   3
               Left            =   3480
               TabIndex        =   140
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
               TabIndex        =   139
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   2
               Left            =   2280
               TabIndex        =   138
               Top             =   1800
               Width           =   735
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   2
               Left            =   1920
               Picture         =   "Eventos_PainelDoEmpresarioNew.frx":5B186
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   2
               Left            =   1920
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Index           =   1
               Left            =   1020
               TabIndex        =   137
               Top             =   1800
               Width           =   795
            End
            Begin VB.Image SetaBaixo 
               Height          =   480
               Index           =   1
               Left            =   600
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
            End
            Begin VB.Image SetaCima 
               Height          =   480
               Index           =   1
               Left            =   600
               Top             =   1680
               Visible         =   0   'False
               Width           =   480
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   8040
               TabIndex        =   136
               Top             =   1320
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   0
               TabIndex        =   135
               Top             =   1005
               Width           =   735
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   0
               TabIndex        =   134
               Top             =   180
               Width           =   735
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   3240
               TabIndex        =   133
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   2040
               TabIndex        =   132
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   4440
               TabIndex        =   131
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   12840
               TabIndex        =   130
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   14040
               TabIndex        =   129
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   5640
               TabIndex        =   128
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   11640
               TabIndex        =   127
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   6840
               TabIndex        =   126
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   9240
               TabIndex        =   125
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   10440
               TabIndex        =   124
               Top             =   1320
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   840
               TabIndex        =   123
               Top             =   1320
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   3240
               TabIndex        =   122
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   840
               TabIndex        =   121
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   8040
               TabIndex        =   120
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   10485
               TabIndex        =   119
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   9240
               TabIndex        =   118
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   6840
               TabIndex        =   117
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   11640
               TabIndex        =   116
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   5640
               TabIndex        =   115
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   14040
               TabIndex        =   114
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   12840
               TabIndex        =   113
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   4440
               TabIndex        =   112
               Top             =   480
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   2040
               TabIndex        =   111
               Top             =   480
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   36
               Left            =   14040
               TabIndex        =   110
               Top             =   1080
               Width           =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   35
               Left            =   12840
               TabIndex        =   109
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   34
               Left            =   11880
               TabIndex        =   108
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   30
               Left            =   10560
               TabIndex        =   107
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   33
               Left            =   9600
               TabIndex        =   106
               Top             =   1080
               Width           =   750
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   32
               Left            =   8550
               TabIndex        =   105
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   31
               Left            =   7320
               TabIndex        =   104
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   29
               Left            =   6240
               TabIndex        =   103
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   28
               Left            =   5040
               TabIndex        =   102
               Top             =   1080
               Width           =   495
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   27
               Left            =   3675
               TabIndex        =   101
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   26
               Left            =   2100
               TabIndex        =   100
               Top             =   1080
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   25
               Left            =   1110
               TabIndex        =   99
               Top             =   1080
               Width           =   795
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   24
               Left            =   14040
               TabIndex        =   98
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   23
               Left            =   9600
               TabIndex        =   97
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   22
               Left            =   10560
               TabIndex        =   96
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   21
               Left            =   11880
               TabIndex        =   95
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   20
               Left            =   12840
               TabIndex        =   94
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   19
               Left            =   5040
               TabIndex        =   93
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   18
               Left            =   6240
               TabIndex        =   92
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   17
               Left            =   7320
               TabIndex        =   91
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   16
               Left            =   8550
               TabIndex        =   90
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   15
               Left            =   3675
               TabIndex        =   89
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   14
               Left            =   2100
               TabIndex        =   88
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   3
               Left            =   1110
               TabIndex        =   87
               Top             =   240
               Width           =   795
            End
         End
         Begin VB.PictureBox PictureGraficoVendas 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            FillColor       =   &H000000FF&
            ForeColor       =   &H80000008&
            Height          =   2295
            Index           =   0
            Left            =   -74880
            ScaleHeight     =   151
            ScaleMode       =   3  'Pixel
            ScaleWidth      =   1135
            TabIndex        =   29
            Top             =   360
            Width           =   17055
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   50
               Left            =   1230
               TabIndex        =   85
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   51
               Left            =   2220
               TabIndex        =   84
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   52
               Left            =   3795
               TabIndex        =   83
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   53
               Left            =   8670
               TabIndex        =   82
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   54
               Left            =   7440
               TabIndex        =   81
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   55
               Left            =   6360
               TabIndex        =   80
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   56
               Left            =   5160
               TabIndex        =   79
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   57
               Left            =   12960
               TabIndex        =   78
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   58
               Left            =   11880
               TabIndex        =   77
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   59
               Left            =   10560
               TabIndex        =   76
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   60
               Left            =   9720
               TabIndex        =   75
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   61
               Left            =   14160
               TabIndex        =   74
               Top             =   240
               Width           =   1080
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   2160
               TabIndex        =   73
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   4560
               TabIndex        =   72
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   12960
               TabIndex        =   71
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   14160
               TabIndex        =   70
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   5760
               TabIndex        =   69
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   11760
               TabIndex        =   68
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   6960
               TabIndex        =   67
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   9360
               TabIndex        =   66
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   10605
               TabIndex        =   65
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   8160
               TabIndex        =   64
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   960
               TabIndex        =   63
               Top             =   600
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   3360
               TabIndex        =   62
               Top             =   600
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   960
               TabIndex        =   61
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   10440
               TabIndex        =   60
               Top             =   1080
               Width           =   1215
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   9360
               TabIndex        =   59
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   6960
               TabIndex        =   58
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   11760
               TabIndex        =   57
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   5760
               TabIndex        =   56
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   14160
               TabIndex        =   55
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   12960
               TabIndex        =   54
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   4560
               TabIndex        =   53
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   2160
               TabIndex        =   52
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   3360
               TabIndex        =   51
               Top             =   1080
               Width           =   1095
            End
            Begin VB.Label Label25 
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   0
               TabIndex        =   50
               Top             =   180
               Width           =   735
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   8160
               TabIndex        =   49
               Top             =   1080
               Width           =   1095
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
               ForeColor       =   &H00800000&
               Height          =   240
               Index           =   86
               Left            =   16320
               TabIndex        =   48
               Top             =   240
               Width           =   555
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   15360
               TabIndex        =   47
               Top             =   600
               Width           =   1575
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   15360
               TabIndex        =   46
               Top             =   1080
               Width           =   1575
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Vendas:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000D&
               Height          =   195
               Index           =   62
               Left            =   120
               TabIndex        =   45
               Top             =   600
               Width           =   705
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Despesas:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000D&
               Height          =   195
               Index           =   63
               Left            =   120
               TabIndex        =   44
               Top             =   1080
               Width           =   900
            End
            Begin VB.Label LabelFinancas 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               Caption         =   "Resultado:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000D&
               Height          =   195
               Index           =   64
               Left            =   90
               TabIndex        =   43
               Top             =   1560
               Width           =   930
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   960
               TabIndex        =   42
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   11760
               TabIndex        =   41
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   10440
               TabIndex        =   40
               Top             =   1560
               Width           =   1215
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   9360
               TabIndex        =   39
               Top             =   1560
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   8160
               TabIndex        =   38
               Top             =   1560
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   6960
               TabIndex        =   37
               Top             =   1560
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   5760
               TabIndex        =   36
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   4560
               TabIndex        =   35
               Top             =   1560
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   3360
               TabIndex        =   34
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   2160
               TabIndex        =   33
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   14160
               TabIndex        =   32
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   12960
               TabIndex        =   31
               Top             =   1560
               Width           =   1095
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
               ForeColor       =   &H000000FF&
               Height          =   300
               Left            =   15360
               TabIndex        =   30
               Top             =   1560
               Width           =   1575
            End
            Begin VB.Line Line3 
               X1              =   64
               X2              =   1136
               Y1              =   96
               Y2              =   96
            End
         End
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
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   5160
         TabIndex        =   27
         Top             =   240
         Width           =   6255
      End
   End
End
Attribute VB_Name = "EventoPaineldoEmpresarioNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Vendas(0 To 31) As Variant
Dim Debts(0 To 31) As Variant

Private Sub SToExit()
      Unload Me
End Sub
Private Sub Form_Load()
       'On Error GoTo errGoForm_Load
        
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
                SCarregaDadosDia Date
                LabelaAnoAtual.Caption = Year(Date)
                LabelAnoAnterior.Caption = Year(Date) - 1
                SCarregaVendasMes
                
        S_EndOFMessage
        Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub
            
errGoForm_Load:
        If IniRegisterSuportEmailErr Then
        Else
        End If
        
        S_EndOFMessage
End Sub


Private Sub SCarregaDadosDia(argDateIs As Date)
        Dim cnnPainelEmpresario As New ADODB.connection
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
             End If
             LblContasaPagar.Caption = Format(LblContasaPagar.Caption, cMaskCurrency)
             .Close
        End With
          
        Set cmdPainelEmpresario.ActiveConnection = CnnConexao
            cmdPainelEmpresario.CommandText = "SP_Return_PE_ContasaReceber"
        Set rstPainelEmpresario = cmdPainelEmpresario.Execute(, Str(argDateIs), adCmdStoredProc)
        With rstPainelEmpresario
             If .RecordCount > 0 Then
                    If Not IsNull(!ContasAReceber) Then LblContasaReceber.Caption = CDbl(LblContasaReceber.Caption) + !ContasAReceber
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
        
        Set rstPainelEmpresario = Nothing
        Set cmdPainelEmpresario = Nothing
        
End Sub

Private Sub SCarregaVendasMes()
        Dim cnnVendasMes As New ADODB.connection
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
        
        CnnConexao.Execute "Delete * from Temp_Graficos"
        
        Dim Count As Integer
        Dim axMes As String
        Dim Vendas As Double
        Count = 1
        Do While Count < 13
                 Select Case Count
                        Case 1
                             axMes = "Janeiro"
                             Vendas = lblJaneiroAtual.Caption
                        Case 2
                             axMes = "Fevereiro"
                             Vendas = lblFevereiroAtual.Caption
                        Case 3
                             axMes = "Março"
                             Vendas = lblMarcoAtual.Caption
                        Case 4
                             axMes = "Abril"
                             Vendas = lblAbrilAtual.Caption
                        Case 5
                             axMes = "Maio"
                             Vendas = lblMaioAtual.Caption
                        Case 6
                             axMes = "Junho"
                             Vendas = lblJunhoAtual.Caption
                        Case 7
                             axMes = "Julho"
                             Vendas = lblJulhoAtual.Caption
                        Case 8
                             axMes = "Agosto"
                             Vendas = lblAgostoAtual.Caption
                        Case 9
                             axMes = "Setembro"
                             Vendas = lblSetembroatual.Caption
                        Case 10
                             axMes = "Outubro"
                             Vendas = lblOutubroAtual.Caption
                        Case 11
                             axMes = "Novembro"
                             Vendas = lblNovembroAtual.Caption
                        Case 12
                             axMes = "Dezembro"
                             Vendas = lblDezembroAtual.Caption
                End Select
                Let IncluirGrafico = "Insert Into Temp_Graficos (Mes, Vendas) " & _
                                      "Values ('" & axMes & "', " & Replace(Replace(Vendas, ".", ""), ",", ".") & ")"
                CnnConexao.Execute (IncluirGrafico)
                
                Count = Count + 1
        Loop
        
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
        
        LblResultadoJaneiro.Caption = Format(CDbl(LblVendasJaneiro.Caption) - CDbl(LblDespesasJaneiro.Caption), cMaskCurrency)
        LblResultadoJaneiro.ForeColor = IIf(CDbl(LblDespesasJaneiro.Caption) > CDbl(LblVendasJaneiro.Caption), vbRed, vbGreen)
        LblResultadoFevereiro.Caption = Format(CDbl(LblVendasFevereiro.Caption) - CDbl(LblDespesasFevereiro.Caption), cMaskCurrency)
        LblResultadoFevereiro.ForeColor = IIf(CDbl(LblDespesasFevereiro.Caption) > CDbl(LblVendasFevereiro.Caption), vbRed, vbGreen)
        LblResultadoMarco.Caption = Format(CDbl(LblVendasMarco.Caption) - CDbl(LblDespesasMarco.Caption), cMaskCurrency)
        LblResultadoMarco.ForeColor = IIf(CDbl(LblDespesasMarco.Caption) > CDbl(LblVendasMarco.Caption), vbRed, vbGreen)
        LblResultadoAbril.Caption = Format(CDbl(LblVendasAbril.Caption) - CDbl(LblDespesasAbril.Caption), cMaskCurrency)
        LblResultadoAbril.ForeColor = IIf(CDbl(LblDespesasAbril.Caption) > CDbl(LblVendasAbril.Caption), vbRed, vbGreen)
        LblResultadoMaio.Caption = Format(CDbl(LblVendasMaio.Caption) - CDbl(LblVendasMaio.Caption), cMaskCurrency)
        LblResultadoMaio.ForeColor = IIf(CDbl(LblDespesasMaio.Caption) > CDbl(LblVendasMaio.Caption), vbRed, vbGreen)
        LblResultadoJunho.Caption = Format(CDbl(LblVendasJunho.Caption) - CDbl(LblDespesasJunho.Caption), cMaskCurrency)
        LblResultadoJunho.ForeColor = IIf(CDbl(LblDespesasJunho.Caption) > CDbl(LblVendasJunho.Caption), vbRed, vbGreen)
        LblResultadoJulho.Caption = Format(CDbl(LblVendasJulho.Caption) - CDbl(LblDespesasJulho.Caption), cMaskCurrency)
        LblResultadoJulho.ForeColor = IIf(CDbl(LblDespesasJulho.Caption) > CDbl(LblVendasJulho.Caption), vbRed, vbGreen)
        LblResultadoAgosto.Caption = Format(CDbl(LblVendasAgosto.Caption) - CDbl(LblDespesasAgosto.Caption), cMaskCurrency)
        LblResultadoAgosto.ForeColor = IIf(CDbl(LblDespesasAgosto.Caption) > CDbl(LblVendasAgosto.Caption), vbRed, vbGreen)
        LblResultadoSetembro.Caption = Format(CDbl(LblVendasSetembro.Caption) - CDbl(LblDespesasSetembro.Caption), cMaskCurrency)
        LblResultadoSetembro.ForeColor = IIf(CDbl(LblDespesasSetembro.Caption) > CDbl(LblVendasSetembro.Caption), vbRed, vbGreen)
        LblResultadoOutubro.Caption = Format(CDbl(LblVendasOutubro.Caption) - CDbl(LblDespesasOutubro.Caption), cMaskCurrency)
        LblResultadoOutubro.ForeColor = IIf(CDbl(LblDespesasOutubro.Caption) > CDbl(LblVendasOutubro.Caption), vbRed, vbGreen)
        LblResultadoNovembro.Caption = Format(CDbl(LblVendasNovembro.Caption) - CDbl(LblDespesasNovembro.Caption), cMaskCurrency)
        LblResultadoNovembro.ForeColor = IIf(CDbl(LblDespesasNovembro.Caption) > CDbl(LblVendasNovembro.Caption), vbRed, vbGreen)
        LblResultadoDezembro.Caption = Format(CDbl(LblVendasDezembro.Caption) - CDbl(LblDespesasDezembro.Caption), cMaskCurrency)
        LblResultadoDezembro.ForeColor = IIf(CDbl(LblDespesasDezembro.Caption) > CDbl(LblVendasDezembro.Caption), vbRed, vbGreen)
        LblResultadoFinal.Caption = Format(CDbl(LblVendasTotal.Caption) - CDbl(LblDespesasTotal.Caption), cMaskCurrency)
        LblResultadoFinal.ForeColor = IIf(CDbl(LblDespesasTotal.Caption) > CDbl(LblVendasTotal.Caption), vbRed, vbGreen)
        
        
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
               Case 2: FrameGraficos.Visible = True: SMontaGraficos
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

Private Sub SMontaGraficos()
 ' Variable to store chart parameters
   Dim chartParameters As String

   chartParameters = "caption=Receitas ;subcaption= Vendas Mensais - Ano 2015;xAxisName=Mes;yAxisName=Vendas;numberPrefix=$"

   ' Connection variable
   Dim connection As ADODB.connection
   ' Recordset variable
   Dim dbRecordSet As ADODB.Recordset
   ' Connection string and SQL command variable
   Dim strSQL As String
   Dim connString As String
   connString = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & IniPathDataBase & ";" & "Persist Security Info=False"
   ' Initializing Connection
   Set connection = New ADODB.connection
   ' Connects to database
   Call connection.Open(connString)
   ' Initializing Recordset
   Set dbRecordSet = New ADODB.Recordset
   ' Setting recordset parameter
   With dbRecordSet
      .ActiveConnection = connection
      .CursorLocation = adUseClient
      .CursorType = adOpenDynamic
   End With
   ' SQL command
   strSQL = "SELECT * FROM Temp_Graficos"
   ' Passing SQL command to recordset
   Call dbRecordSet.Open(strSQL)

   ' Passing Chart Parameters
   Call FCgraficos.Data.setChartParams(chartParameters)

   ' Passing recordset reference to FusionChart component
   Call FCgraficos.Data.addDataFromDatabase(dbRecordSet, "Vendas", "Mes")
   ' Calls render chart method
   FCgraficos.RenderChart
FCgraficos.Refresh
End Sub






