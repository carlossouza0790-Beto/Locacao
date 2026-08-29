VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   8580
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   14820
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   14820
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameConsulta 
      Height          =   8535
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin VB.Frame Frame8 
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
         Height          =   2055
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   12615
         Begin VB.Frame FrameDate 
            ForeColor       =   &H00800000&
            Height          =   1215
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   3615
            Begin rdActiveDate.ActiveDate actDateBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   4
               Top             =   240
               Width           =   1455
               _ExtentX        =   2566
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
            Begin rdActiveDate.ActiveDate actDateEndBegin 
               Height          =   315
               Left            =   2040
               TabIndex        =   5
               Top             =   720
               Width           =   1455
               _ExtentX        =   2566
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
            Begin VB.Label LabelImpression 
               AutoSize        =   -1  'True
               Caption         =   "Data Final:"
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
               Left            =   480
               TabIndex        =   7
               Top             =   720
               Width           =   1080
            End
            Begin VB.Label LabelImpression 
               AutoSize        =   -1  'True
               Caption         =   "Data Inicial:"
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
               Index           =   3
               Left            =   360
               TabIndex        =   6
               Top             =   240
               Width           =   1200
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   1
            Left            =   10680
            TabIndex        =   8
            ToolTipText     =   "Pesquisar Clientes "
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Pesquisar      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "F.frx":0000
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   2
            Left            =   10680
            TabIndex        =   9
            ToolTipText     =   "Gerar Arquivo para Contabilidade"
            Top             =   840
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Gerar Arquivo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "F.frx":0209
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   495
            Index           =   0
            Left            =   10680
            TabIndex        =   10
            ToolTipText     =   "Sair da consulta"
            Top             =   1440
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   873
            Caption         =   "Sair                "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "F.frx":03F2
            BackColor       =   14215660
         End
      End
      Begin VB.TextBox txtTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   420
         Left            =   12600
         MaxLength       =   10
         TabIndex        =   1
         Tag             =   "N"
         Top             =   8040
         Width           =   2055
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   5535
         Left            =   120
         TabIndex        =   11
         Top             =   2400
         Width           =   14535
         _ExtentX        =   25638
         _ExtentY        =   9763
         _Version        =   393216
         ForeColorFixed  =   8388608
         ScrollBars      =   2
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "F.frx":05E6
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   11520
         TabIndex        =   12
         Top             =   8040
         Width           =   1335
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
