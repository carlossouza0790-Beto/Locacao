VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form TabelaCep 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Código de Endereçamento Postal - CEP"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6735
   Icon            =   "Tabela_Cep.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   6735
   Begin TabDlg.SSTab SSTabCep 
      Height          =   5175
      Left            =   0
      TabIndex        =   6
      Top             =   840
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   9128
      _Version        =   393216
      TabOrientation  =   1
      TabHeight       =   706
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
      TabCaption(0)   =   "Consulta Cep"
      TabPicture(0)   =   "Tabela_Cep.frx":030A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "fraCep(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Importação"
      TabPicture(1)   =   "Tabela_Cep.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "fraCep(1)"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "LayOut"
      TabPicture(2)   =   "Tabela_Cep.frx":0342
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "fraCep(2)"
      Tab(2).ControlCount=   1
      Begin VB.Frame fraCep 
         Caption         =   "Layout de Importaçao"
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
         Height          =   4575
         Index           =   2
         Left            =   -74880
         TabIndex        =   36
         Top             =   120
         Width           =   6495
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   12
            Left            =   3225
            MaxLength       =   10
            TabIndex        =   64
            Text            =   "0"
            Top             =   2640
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   13
            Left            =   5625
            MaxLength       =   10
            TabIndex        =   63
            Text            =   "0"
            Top             =   2640
            Width           =   800
         End
         Begin VB.Frame fraCep 
            Caption         =   "View do posicionamento do arquivo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   1695
            Index           =   4
            Left            =   120
            TabIndex        =   61
            Top             =   2880
            Width           =   6255
            Begin VB.ListBox lisPosicao 
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1260
               Left            =   120
               TabIndex        =   62
               Top             =   360
               Width           =   6015
            End
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   11
            Left            =   5640
            MaxLength       =   10
            TabIndex        =   54
            Text            =   "0"
            Top             =   2280
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   10
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   53
            Text            =   "0"
            Top             =   2280
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   9
            Left            =   5640
            MaxLength       =   101
            TabIndex        =   52
            Text            =   "0"
            Top             =   1920
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   8
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   51
            Text            =   "0"
            Top             =   1920
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   7
            Left            =   5640
            MaxLength       =   10
            TabIndex        =   50
            Text            =   "0"
            Top             =   1560
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   6
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   49
            Text            =   "0"
            Top             =   1560
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   5
            Left            =   5640
            MaxLength       =   10
            TabIndex        =   48
            Text            =   "0"
            Top             =   1200
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   4
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   47
            Text            =   "0"
            Top             =   1200
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   3
            Left            =   5640
            MaxLength       =   10
            TabIndex        =   46
            Text            =   "0"
            Top             =   840
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   2
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   45
            Text            =   "0"
            Top             =   840
            Width           =   1000
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   1
            Left            =   5640
            MaxLength       =   10
            TabIndex        =   44
            Text            =   "0"
            Top             =   480
            Width           =   800
         End
         Begin VB.TextBox txtPosicao 
            Alignment       =   1  'Right Justify
            Height          =   285
            Index           =   0
            Left            =   3240
            MaxLength       =   10
            TabIndex        =   43
            Text            =   "0"
            Top             =   480
            Width           =   1000
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Estado: Posiçao inicial em"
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
            Index           =   13
            Left            =   765
            TabIndex        =   66
            Top             =   2640
            Width           =   2370
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   12
            Left            =   4305
            TabIndex        =   65
            Top             =   2640
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   11
            Left            =   4320
            TabIndex        =   60
            Top             =   2280
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   10
            Left            =   4320
            TabIndex        =   59
            Top             =   1920
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   9
            Left            =   4320
            TabIndex        =   58
            Top             =   1560
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   8
            Left            =   4320
            TabIndex        =   57
            Top             =   1200
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   7
            Left            =   4320
            TabIndex        =   56
            Top             =   840
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Comprimento:"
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
            Index           =   6
            Left            =   4320
            TabIndex        =   55
            Top             =   480
            Width           =   1245
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Codigo Postal: Posiçao inicial em"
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
            Index           =   5
            Left            =   135
            TabIndex        =   42
            Top             =   2280
            Width           =   3000
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Logradouro: Posiçao inicial em"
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
            Index           =   4
            Left            =   360
            TabIndex        =   41
            Top             =   1920
            Width           =   2775
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Complemento: Posiçao inicial em"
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
            Index           =   3
            Left            =   150
            TabIndex        =   40
            Top             =   1560
            Width           =   2985
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Bairro: Posiçao inicial em"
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
            Index           =   2
            Left            =   870
            TabIndex        =   39
            Top             =   1200
            Width           =   2265
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Cidade: Posiçao inicial em"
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
            Index           =   1
            Left            =   750
            TabIndex        =   38
            Top             =   840
            Width           =   2385
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Endereço: Posiçao inicial em"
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
            Index           =   0
            Left            =   525
            TabIndex        =   37
            Top             =   480
            Width           =   2610
         End
      End
      Begin VB.Frame fraCep 
         Caption         =   "Importação"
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
         Height          =   4575
         Index           =   1
         Left            =   -74880
         TabIndex        =   16
         Top             =   120
         Width           =   6495
         Begin VB.Frame fraCep 
            Caption         =   "Base do arquivo de CEP´s - (Ex.: CEP_SP.TXT)"
            Height          =   615
            Index           =   3
            Left            =   120
            TabIndex        =   70
            Top             =   240
            Width           =   6255
            Begin VB.TextBox txtPath 
               Height          =   315
               Left            =   120
               TabIndex        =   72
               Top             =   240
               Width           =   5625
            End
            Begin VB.CommandButton butTabelas 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   300
               Index           =   0
               Left            =   5760
               Picture         =   "Tabela_Cep.frx":035E
               Style           =   1  'Graphical
               TabIndex        =   71
               Top             =   240
               Width           =   375
            End
         End
         Begin VB.CommandButton butOK 
            BackColor       =   &H00C0C0C0&
            Enabled         =   0   'False
            Height          =   600
            Index           =   1
            Left            =   5760
            Picture         =   "Tabela_Cep.frx":04E8
            Style           =   1  'Graphical
            TabIndex        =   69
            ToolTipText     =   "Para o processo iniciado..."
            Top             =   3240
            Width           =   600
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   6
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   67
            Text            =   "0"
            Top             =   3120
            Width           =   855
         End
         Begin VB.CheckBox cheSubstituir 
            Caption         =   "Substituir Ceps encontrados ?"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   120
            TabIndex        =   34
            Top             =   3480
            Width           =   3015
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   5
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   32
            Text            =   "0"
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   4
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   31
            Text            =   "0"
            Top             =   2400
            Width           =   855
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   3
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   30
            Text            =   "0"
            Top             =   2040
            Width           =   855
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   2
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   29
            Text            =   "0"
            Top             =   1680
            Width           =   855
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   0
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   28
            Text            =   "0"
            Top             =   960
            Width           =   855
         End
         Begin VB.TextBox txtImportacao 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Height          =   315
            Index           =   1
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   27
            Text            =   "0"
            Top             =   1320
            Width           =   855
         End
         Begin VB.CommandButton butOK 
            BackColor       =   &H00C0C0C0&
            Enabled         =   0   'False
            Height          =   600
            Index           =   0
            Left            =   5760
            Picture         =   "Tabela_Cep.frx":07F2
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Inicia o processo de importaçao do cep..."
            Top             =   3840
            Width           =   600
         End
         Begin MSComctlLib.ProgressBar proBairro 
            Height          =   3495
            Left            =   5280
            TabIndex        =   19
            Top             =   960
            Visible         =   0   'False
            Width           =   270
            _ExtentX        =   476
            _ExtentY        =   6165
            _Version        =   393216
            Appearance      =   1
            Orientation     =   1
            Scrolling       =   1
         End
         Begin MSComctlLib.ProgressBar proCidade 
            Height          =   3495
            Left            =   4320
            TabIndex        =   18
            Top             =   960
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   6165
            _Version        =   393216
            Appearance      =   1
            Orientation     =   1
            Scrolling       =   1
         End
         Begin MSComctlLib.ProgressBar proCep 
            Height          =   3495
            Left            =   3240
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   6165
            _Version        =   393216
            Appearance      =   1
            Orientation     =   1
            Scrolling       =   1
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Total da Importaçao:"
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
            Index           =   6
            Left            =   360
            TabIndex        =   68
            Top             =   3120
            Width           =   1860
         End
         Begin VB.Label Label8 
            Caption         =   "Após a importação é necessário que saida da janela de CEP para atualiza-lo para novas Consulta."
            ForeColor       =   &H00000080&
            Height          =   615
            Left            =   120
            TabIndex        =   35
            Top             =   3840
            Width           =   2535
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Total de Substituido:"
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
            Index           =   5
            Left            =   360
            TabIndex        =   26
            Top             =   2760
            Visible         =   0   'False
            Width           =   1830
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Importado para Outros:"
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
            Index           =   4
            Left            =   135
            TabIndex        =   25
            Top             =   2400
            Width           =   2055
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Importado para Bairro:"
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
            Index           =   3
            Left            =   180
            TabIndex        =   24
            Top             =   2040
            Width           =   2010
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Importado para Cidade:"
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
            Index           =   2
            Left            =   60
            TabIndex        =   23
            Top             =   1680
            Width           =   2130
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Importado para Cep:"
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
            Index           =   1
            Left            =   345
            TabIndex        =   22
            Top             =   1320
            Width           =   1845
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Total de Registros:"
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
            Index           =   0
            Left            =   480
            TabIndex        =   21
            Top             =   960
            Width           =   1710
         End
         Begin VB.Image Image3 
            Height          =   480
            Left            =   4800
            Picture         =   "Tabela_Cep.frx":0AFC
            Top             =   3960
            Width           =   480
         End
         Begin VB.Image Image2 
            Height          =   720
            Left            =   3600
            Picture         =   "Tabela_Cep.frx":0E06
            Top             =   3840
            Width           =   720
         End
         Begin VB.Image Image1 
            Height          =   480
            Left            =   2760
            Picture         =   "Tabela_Cep.frx":35A8
            Top             =   3960
            Width           =   480
         End
      End
      Begin VB.Frame fraCep 
         Caption         =   "Consulta"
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
         Height          =   4575
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   6495
         Begin VB.TextBox txtLogradouro 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   75
            Top             =   2040
            Width           =   3135
         End
         Begin MSComctlLib.ListView ListViewCep 
            Height          =   1695
            Left            =   120
            TabIndex        =   74
            Top             =   2760
            Width           =   6255
            _ExtentX        =   11033
            _ExtentY        =   2990
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   14737632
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
         Begin SimpleCombo.Combo comBairro 
            Height          =   315
            Left            =   1440
            TabIndex        =   3
            Top             =   1320
            Width           =   3135
            _ExtentX        =   5530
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
         Begin SimpleCombo.Combo comCidade 
            Height          =   315
            Left            =   1440
            TabIndex        =   2
            Top             =   960
            Width           =   3135
            _ExtentX        =   5530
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
         Begin VB.TextBox txtEndereco 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   1
            Top             =   600
            Width           =   4935
         End
         Begin VB.TextBox txtCep 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1440
            MaxLength       =   8
            TabIndex        =   0
            Top             =   240
            Width           =   975
         End
         Begin VB.CommandButton butCep 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Por &Cep"
            Enabled         =   0   'False
            Height          =   375
            Index           =   0
            Left            =   4680
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   1035
            Width           =   1695
         End
         Begin VB.CommandButton butCep 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Por &Endereço"
            Enabled         =   0   'False
            Height          =   375
            Index           =   1
            Left            =   4680
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1440
            Width           =   1695
         End
         Begin VB.TextBox txtComplemento 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   5
            Top             =   2400
            Width           =   4935
         End
         Begin SimpleCombo.Combo comEstado 
            Height          =   315
            Left            =   1440
            TabIndex        =   4
            Top             =   1680
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            AutoDropDown    =   -1  'True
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
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Estado:"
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
            Left            =   735
            TabIndex        =   33
            Top             =   1680
            Width           =   690
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Endereço:"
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
            Left            =   345
            TabIndex        =   15
            Top             =   600
            Width           =   1080
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cidade:"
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
            Left            =   720
            TabIndex        =   14
            Top             =   960
            Width           =   705
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro:"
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
            Left            =   840
            TabIndex        =   13
            Top             =   1320
            Width           =   585
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Cep:"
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
            Left            =   930
            TabIndex        =   12
            Top             =   240
            Width           =   495
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Logradouro:"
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
            Left            =   330
            TabIndex        =   11
            Top             =   2040
            Width           =   1095
         End
         Begin VB.Label LabelCep 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Complemento:"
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
            TabIndex        =   10
            Top             =   2400
            Width           =   1305
         End
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   6120
      Top             =   120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   5
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":38B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":3D06
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":415A
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":4476
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":A71E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   73
      Top             =   6000
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Tabela_Cep.frx":AB72
            Text            =   "F8_Nova"
            TextSave        =   "F8_Nova"
            Object.ToolTipText     =   "Permite fazer nova consulta"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":10E1A
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Permite Sair da consulta de CEP.  [ESC]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Picture         =   "Tabela_Cep.frx":1126E
            Object.ToolTipText     =   "CEP  atual. / Quantidade de CEPs."
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tooButtom 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   76
      Top             =   0
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   1482
      ButtonWidth     =   2249
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Importar"
            Key             =   "keyImportar"
            Object.ToolTipText     =   "Importador de Cep - Padrão do Fornecedor"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Nova Consulta"
            Key             =   "keyConsulta"
            Object.ToolTipText     =   "Nova Consulta de CEP"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keyGravar"
            Object.ToolTipText     =   "Grava layout de CEP.  [F7]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keySair"
            Object.ToolTipText     =   "Sair da (Tabela) de CEP.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "TabelaCep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstCep As New ADODB.Recordset
Dim rstCidade As New ADODB.Recordset
Dim rstBairro As New ADODB.Recordset
Dim rstEstado As New ADODB.Recordset

Dim SqlViewCep As String
Dim SqlViewCidade As String
Dim SqlViewBairro As String
Dim SqlViewEstado As String

Dim ContaLinha As Integer
Dim LinhaCarregada As String
Dim xEndereco As String
Dim zEndereco As String
Dim zRestoDoEndereco As String
Dim xCidade As String
Dim xBairro As String
Dim xEstado As String
Dim xLogradouro As String
Dim xComplemento As String
Dim xCep As String
Dim xúltimoCep As String

Dim lResearchTables As Boolean
Dim lParaProcesso As Boolean
Dim LiCepID As ListItem

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToNew()
        Dim a As Integer
        
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If
        
        For a = 0 To txtImportacao.Count - 1
            txtImportacao(a).Text = 0
        Next
        txtPath.Text = vbNullString
        cheSubstituir.Value = 0
        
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

Private Sub SSaveContinue()
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "Total", txtImportacao(0).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalCep", txtImportacao(1).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalCidade", txtImportacao(2).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalBairro", txtImportacao(3).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalOutros", txtImportacao(4).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "Importados", txtImportacao(6).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "últimoCep", xCep
End Sub

Private Sub SToLoadLayOut()
           If IniToEnvironmentTratamentoDeErros Then
              On Error GoTo 0
           Else
               On Error GoTo errGoSToLoad
           End If

        S_Message "Carregando informacoes do layout"
                    txtPosicao(0).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Endereco")
                    txtPosicao(2).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Cidade")
                    txtPosicao(4).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Bairro")
                    txtPosicao(6).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Complemento")
                    txtPosicao(8).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Logradouro")
                    txtPosicao(10).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Codigo Postal")
                    txtPosicao(12).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Initial", "Estado")
                    
                    txtPosicao(1).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Endereco")
                    txtPosicao(3).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Cidade")
                    txtPosicao(5).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Bairro")
                    txtPosicao(7).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Complemento")
                    txtPosicao(9).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Logradouro")
                    txtPosicao(11).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Codigo Postal")
                    txtPosicao(13).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "End", "Estado")
                    
                    txtImportacao(0).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "Total")
                    txtImportacao(1).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "TotalCep")
                    txtImportacao(2).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "TotalCidade")
                    txtImportacao(3).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "TotalBairro")
                    txtImportacao(4).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "TotalOutros")
                    txtImportacao(6).Text = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "Importados")
                    xúltimoCep = F_ReadINI(App.Path & "\JJElevadores.ini", "Importation", "últimoCep")
        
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

Private Sub SSaveLayOut()
        'posicionamento
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Endereco", txtPosicao(0).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Cidade", txtPosicao(2).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Bairro", txtPosicao(4).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Complemento", txtPosicao(6).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Logradouro", txtPosicao(8).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Codigo Postal", txtPosicao(10).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Initial", "Estado", txtPosicao(12).Text
        
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Endereco", txtPosicao(1).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Cidade", txtPosicao(3).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Bairro", txtPosicao(5).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Complemento", txtPosicao(7).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Logradouro", txtPosicao(9).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Codigo Postal", txtPosicao(11).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "End", "Estado", txtPosicao(13).Text
        
        'importacao interrompida...
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "Total", txtImportacao(0).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalCep", txtImportacao(1).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalCidade", txtImportacao(2).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalBairro", txtImportacao(3).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "TotalOutros", txtImportacao(4).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "Importados", txtImportacao(6).Text
        S_WriteINI App.Path & "\JJElevadores.ini", "Importation", "últimoCep", xCep

        MsgBox "Posicionamento gravado com sucesso..."
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        SConsultation
                 
        With rstCep
               If rstCep.BOF Then GoTo GoSToLoad
               If rstCep.EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                            If Not IsNull(!CodigoPostal) Then txtCep.Text = !CodigoPostal
                            If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                            If Not IsNull(!ID_Cidade) Then comCidade.ID = !ID_Cidade
                            If Not IsNull(!ID_Bairro) Then comBairro.ID = !ID_Bairro
                            If Not IsNull(!ID_Estado) Then comEstado.ID = !ID_Estado
                            If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                            If Not IsNull(!Logradouro) Then txtLogradouro.Text = !Logradouro
        End With
        
GoSToLoad:
        S_EndOFMessage
End Sub

Private Sub SConsultation()
        Dim Controles As Control
        
        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        comCidade.ID = 0
                        comBairro.ID = 0
                        comEstado.ID = 0
End Sub

Private Sub SToMatter()
        If SSTabCep.Tab = 0 Then
           SSTabCep.Tab = 1
        Else
           SSTabCep.Tab = 0
        End If
End Sub

Private Sub SListViewCep()
        Dim CountForBar As Integer
        
        S_Message "Cria o cabecalho..."
                       With ListViewCep
                              .ColumnHeaders.Clear
                              .ListItems.Clear
                              .ColumnHeaders.Add , , "ID", 0
                              .ColumnHeaders.Add , , "Cep", 1000, lvwColumnLeft
                              .ColumnHeaders.Add , , "Endereço", 6680, lvwColumnLeft
                        End With
                        
        S_Message "Carga de registro..."
                        With rstCep
                               If .RecordCount > 0 Then .MoveFirst
                               Do While Not .EOF
                                            Let CountForBar = CountForBar + 1
                                            Set LiCepID = ListViewCep.ListItems.Add(, "ID" & Str(rstCep!ID_Cep), rstCep!ID_Cep)
                                            LiCepID.SubItems(1) = IIf(IsNull(!CodigoPostal), vbNullString, !CodigoPostal)
                                            LiCepID.SubItems(2) = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                                            
                                            .MoveNext
                               Loop
                        End With

        S_EndOFMessage
End Sub

Private Sub butCep_Click(Index As Integer)
        Dim InstrucaoSql As String
        Dim xSequencia As String
        
        Select Case Index
               Case 0: Let xSequencia = txtCep.Text
               Case 1: Let xSequencia = txtEndereco.Text
        End Select
        
        If Trim(xSequencia) = vbNullString Then
           S_ErroBox "Campo vazio...", _
                         "Não informado o CEP e/ou Endereço para iniciar busca... Informe o CEP e/ou Endereço que deseja consultar...", _
                         "Busca Cancelada..."
           Exit Sub
        End If
        
        Select Case Index
               Case 0: Let InstrucaoSql = "CodigoPostal like '" & xSequencia & "*'"
               Case 1: Let InstrucaoSql = "Endereco like '" & xSequencia & "*'"
        End Select
        
        S_Message "Estabelecendo conexão o Banco de dados..."
                        Let SqlViewCep = "Select * " & _
                                         "From SystemTabela_Cep " & _
                                         "Where SystemTabela_Cep.FlagExclusao=False and " & InstrucaoSql & _
                                         " Order By SystemTabela_Cep.CodigoPostal"
                        rstCep.Close
                        Set rstCep = CreateObject("ADODB.RecordSet")
                        Set rstCep.ActiveConnection = CnnConexao
                        rstCep.Open SqlViewCep, , adOpenKeyset, adCmdTable
                        If rstCep.RecordCount = 0 Then
                           S_ErroBox "Tabela Vazia...", "O Arquivo de CEP esta vazio, impossibilitando a busca.  Verifique se houve cadastro.", "Busca Cancelada..."
                           Exit Sub
                        End If
        
        S_Message "Configurando grade de informação..."
                        StatusBarShotCut.Panels(3).Text = rstCep.RecordCount
                        SListViewCep
End Sub

Private Sub butOK_Click(Index As Integer)
        Dim xTotalDeRegistro As Long
        Dim xProximoRegistro As Long
        Dim xProximaCidade As Long
        Dim xProximoBairro As Long
        Dim xProximoCep As Long
        Dim xProximoOutros As Long
        Dim xProximoSubstituir As Long
        
        Dim xIdCidade As Long
        Dim xIdBairro As Long
        Dim xIdEstado As Long
        Dim xIdLogradouro As Long
        Dim xFor As Long
        Dim xVerdadeiro As Boolean
        Dim xGravar As Boolean
        Dim bContinuar As Boolean
        
        Dim MyLocation, MyLine
        
        Select Case Index
               Case 0
                    S_Message "Verificando se existe o arquivo..."
                                If Dir(txtPath.Text) = vbNullString Then
                                   S_ErroBox "Tabela não Existe...", "O arquivo de CEP informado esta fora do padrão de leitura. Procure junto ao seu fornecedor o arquivo de CEP Padronizado.", "Validação de Arquivo..."
                                   Exit Sub
                                End If
                    
                    SToLoadLayOut
                    
                    S_Message "Verificando se existe layout de posicionamento..."
                                If CDbl(txtPosicao(0).Text) = 0 Then
                                   S_ErroBox "Sem Layout...", "Nao Existe layout para posicionar as informaçao da base.  Utilize a Aba de layout para indicar as posicoes correspondentes dos campos...", "Falta informacao no parametro..."
                                   Exit Sub
                                End If
                    
                    S_Message "Verificando se ha continuaçao..."
                                If CDbl(txtImportacao(0).Text) > 0 Then
                                   If MsgBox("Deseja continuar de onde havia parado (último Cep: " & xúltimoCep & ") ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Continuaçao...") = vbYes Then
                                      bContinuar = True
                                      Let xProximoCep = txtImportacao(1).Text
                                      Let xProximaCidade = txtImportacao(2).Text
                                      Let xProximoBairro = txtImportacao(3).Text
                                      Let xProximoOutros = txtImportacao(4).Text
                                   End If
                                End If
                    
                    S_Message "Desativando start..."
                                butOK(0).Enabled = False
                                butOK(1).Enabled = True
                                fraCep(3).Enabled = False
            
                    S_Message "Abertura do arquivo texto..."
                                Open txtPath.Text For Input Lock Read As #1
                    
                    S_Message "Determinado o tamanho do arquivo..."
                                Do While Not EOF(1)
                                   Line Input #1, MyLine
                                   Let xTotalDeRegistro = xTotalDeRegistro + 1
                                Loop
                                Close #1
                        
                    S_Message "Estabelece barras de processos..."
                                proCep.Max = xTotalDeRegistro
                                proCep.Min = 0: proCep.Visible = True
                                proCidade.Max = xTotalDeRegistro
                                proCidade.Min = 0: proCidade.Visible = True
                                proBairro.Max = xTotalDeRegistro
                                proBairro.Min = 0: proBairro.Visible = True
                                
                                txtImportacao(0).Text = xTotalDeRegistro
                                txtImportacao(0).Refresh
                    
                    S_Message "Inicia importação..."
                                Open txtPath.Text For Input Lock Read As #1
                                Do While Not EOF(1)
                                   Let xProximoRegistro = xProximoRegistro + 1
                                   DoEvents
                                   If lParaProcesso Then Exit Sub
                                   
                                   Let xEndereco = vbNullString
                                   Let xCidade = vbNullString
                                   Let xBairro = vbNullString
                                   Let xEstado = vbNullString
                                   Let xLogradouro = vbNullString
                                   Let xComplemento = vbNullString
                                   Let xCep = vbNullString
                                   
                                   Line Input #1, LinhaCarregada
                                   
                                   If bContinuar Then
                                      Let xCep = Trim(Mid(LinhaCarregada, txtPosicao(10).Text, txtPosicao(11).Text))
                                      If xCep = xúltimoCep Then bContinuar = False
                                   Else
                                       ' separa o endereco
                                       Let xEndereco = F_ChangerAccent(Trim(Mid(LinhaCarregada, txtPosicao(0).Text, txtPosicao(1).Text)))
                                        
                                       ' separa o Cidade
                                       Let xCidade = F_ChangerAccent(Trim(Mid(LinhaCarregada, txtPosicao(2).Text, txtPosicao(3).Text)))
                                        
                                       ' separa o bairro
                                       Let xBairro = F_ChangerAccent(Trim(Mid(LinhaCarregada, txtPosicao(4).Text, txtPosicao(5).Text)))
                                        
                                       ' separa o complemento
                                       Let xComplemento = F_ChangerAccent(Trim(Mid(LinhaCarregada, txtPosicao(6).Text, txtPosicao(7))))
                                        
                                       ' separa o cep
                                       Let xCep = Trim(Mid(LinhaCarregada, txtPosicao(10).Text, txtPosicao(11).Text))
                            
                                        ' separa o logradouro
                                        Let xLogradouro = Trim(Mid(LinhaCarregada, txtPosicao(8).Text, txtPosicao(9).Text))
                                         
                                        ' separa o estado
                                        Let xEstado = Right(Trim(Mid(LinhaCarregada, txtPosicao(12).Text, txtPosicao(13).Text)), 2)
                                         
                                        If rstCep.RecordCount > 0 Then rstCep.MoveFirst
                                        rstCep.Find "CodigoPostal='" & xCep & "'"
                                        If rstCep.EOF Then
                                           ' grava e/ou le a Cidade
                                           If xCidade <> vbNullString Then
                                              If rstCidade.RecordCount > 0 Then rstCidade.MoveFirst
                                              rstCidade.Find "Cidade='" & xCidade & "'"
                                              If rstCidade.EOF Then
                                                 rstCidade.AddNew
                                                 rstCidade!Cidade = xCidade
                                                 If IsNull(rstCidade!DataCadastro) Then rstCidade!DataCadastro = Date
                                                 rstCidade.Update
                                                 
                                                 Let xIdCidade = rstCidade!ID_Cidade
                                                 xProximaCidade = xProximaCidade + 1
                                              Else
                                                 Let xIdCidade = rstCidade!ID_Cidade
                                              End If
                                              proCidade.Value = xProximaCidade
                                           End If
                                            
                                           ' grava e/ou le a bairro
                                           If xBairro <> vbNullString Then
                                              If rstBairro.RecordCount > 0 Then rstBairro.MoveFirst
                                              rstBairro.Find "Bairro='" & xBairro & "'"
                                              If rstBairro.EOF Then
                                                 rstBairro.AddNew
                                                 rstBairro!Bairro = xBairro
                                                 If IsNull(rstBairro!DataCadastro) Then rstBairro!DataCadastro = Date
                                                 rstBairro.Update
                                    
                                                 Let xIdBairro = rstBairro!ID_Bairro
                                                 xProximoBairro = xProximoBairro + 1
                                              Else
                                                 Let xIdBairro = rstBairro!ID_Bairro
                                              End If
                                              proBairro.Value = xProximoBairro
                                           End If
                                            
                                           ' procurando estados
                                           If xEstado <> vbNullString Then
                                              If rstEstado.RecordCount > 0 Then rstEstado.MoveFirst
                                              rstEstado.Find "Estado='" & xEstado & "'"
                                              If rstEstado.EOF Then
                                                 rstEstado.AddNew
                                                 rstEstado!Estado = xEstado
                                                 If IsNull(rstEstado!DataCadastro) Then rstEstado!DataCadastro = Date
                                                 rstEstado.Update
                                             
                                                 Let xIdEstado = rstEstado!ID_Estado
                                                 xProximoOutros = xProximoOutros + 1
                                              Else
                                                 Let xIdEstado = rstEstado!ID_Estado
                                              End If
                                           End If
                                                
                                           Let xGravar = True
                                           Let xProximoCep = xProximoCep + 1
                                       End If
                                    
                                       If cheSubstituir.Value Then
                                          Let xGravar = True
                                          Let xProximoSubstituir = xProximoSubstituir + 1
                                          txtImportacao(5).Text = xProximoSubstituir
                                       End If
                       
                                       S_Message "Corrigindo o Endereco..."
                                                    Let xVerdadeiro = True
                                                    For xFor = 1 To Len(xEndereco)
                                                        If Mid(xEndereco, xFor, 1) = "-" Then
                                                           xVerdadeiro = False
                                                        End If
                                                           
                                                        If xVerdadeiro Then
                                                           Let zEndereco = zEndereco + Mid(xEndereco, xFor, 1)
                                                        Else
                                                           Let zRestoDoEndereco = zRestoDoEndereco + Mid(xEndereco, xFor, 1)
                                                        End If
                                                    Next
                                    
                                       S_Message "Gravando Novo Cep..."
                                                   If xGravar Then
                                                      If xCep <> vbNullString Then
                                                         If cheSubstituir.Value = 0 Then rstCep.AddNew
                                                         rstCep!CodigoPostal = xCep
                                                         If zEndereco <> vbNullString Then rstCep!Endereco = Left(zEndereco, 50)
                                                         If xIdBairro <> 0 Then rstCep!ID_Bairro = xIdBairro
                                                         If xIdCidade <> 0 Then rstCep!ID_Cidade = xIdCidade
                                                         If xIdEstado <> 0 Then rstCep!ID_Estado = xIdEstado
                                                         If xComplemento <> vbNullString Then rstCep!Complemento = xComplemento + zRestoDoEndereco
                                                         If xIdLogradouro <> 0 Then rstCep!ID_Logradouro = xIdLogradouro
                                                         If IsNull(rstCep!DataCadastro) Then rstCep!DataCadastro = Date
                                                         rstCep.Update
                                                      End If
                                                   End If
                                                End If
                       
                                    If Not bContinuar Then
                                       Let xGravar = False
                                       txtImportacao(1).Text = xProximoCep
                                       txtImportacao(1).Refresh
                                       txtImportacao(2).Text = xProximaCidade
                                       txtImportacao(2).Refresh
                                       txtImportacao(3).Text = xProximoBairro
                                       txtImportacao(3).Refresh
                                       txtImportacao(4).Text = xProximoOutros
                                       txtImportacao(4).Refresh
                                       txtImportacao(6).Text = xProximoRegistro
                                       txtImportacao(6).Refresh
                                    End If
                                    
                                    proCep.Value = xProximoRegistro
                                    
                                    Let zEndereco = vbNullString
                                    Let zRestoDoEndereco = vbNullString
                    Loop
                    Close #1
                    
                    MsgBox "Importação Concluida...", vbExclamation, "Importação."
                    proCep.Visible = False
                    proCidade.Visible = False
                    proBairro.Visible = False
                    
                    SToNew
                    SSaveContinue
               Case 1
                    If MsgBox("Deseja parar a importaçao ?", _
                                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                 "Pedido de cancelamento...") = vbYes Then
                       Let lParaProcesso = True
                       butOK(0).Enabled = True
                       butOK(1).Enabled = False
                       fraCep(3).Enabled = True
                       Close #1
                       
                       'gravando posicionamento da leitura do arquivo .txt
                       SSaveContinue
                       SToNew
                    End If
        End Select
        
        SSTabCep.Tab = 0
        
        StatusBarShotCut.Panels(3).Text = rstCep.RecordCount
        S_EndOFMessage
End Sub

Private Sub butTabelas_Click(Index As Integer)
        S_Message "Procurando caminho do arquivo de CEP padrão TXT..."
                        With HBSLoc.diaCaminhos
                               .DialogTitle = "Indique onde esta o arquivo .TXT padrão CEP"
                               .InitDir = App.Path
                        
                               .FileName = "*.txt"
                               .Action = 2
                            
                               If Not .CancelError Then
                                  txtPath.Text = .FileName
                               End If
                        End With
                        
        S_EndOFMessage
End Sub

Private Sub cheSubstituir_Click()
        If cheSubstituir.Value Then
           Label7(5).Visible = True
           txtImportacao(5).Visible = True
        Else
           Label7(5).Visible = False
           txtImportacao(5).Visible = False
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF8: If StatusBarShotCut.Panels(1).Enabled Then SToNew
                  Case vbKeyEscape: SToExit
                  Case vbKeyControl: SSTabCep.Tab = Choose(SSTabCep.Tab + 1, 1, 2, 3, 0)
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If

        S_Message "Inicionando janela do Cep..."
                        S_CenterFormsSon HBSLoc, TabelaCep, 800
                        If IniToShowWindowsWithEffect Then S_ExplodeForm Me, 500
                        Show
        
        S_Message "Verificando se existe arquivo..."
                        lResearchTables = F_ResearchTables("SystemTabela_Cep")
                        If Not lResearchTables Then
                           S_ErroBox "Tabela não existe...", "A tabela Cep não existe no banco de dados atual...", "Verificação de Tabelas..."
                           S_ButtonOnOff Me, tooButtom, StatusBarShotCut, lResearchTables
                           Exit Sub
                        End If
                        lResearchTables = F_ResearchTables("SystemTabela_Cidade")
                        If Not lResearchTables Then
                           S_ErroBox "Tabela não existe...", "A tabela Cidade não existe no banco de dados atual...", "Verificação de Tabelas..."
                           S_ButtonOnOff Me, tooButtom, StatusBarShotCut, lResearchTables
                           Exit Sub
                        End If
                        lResearchTables = F_ResearchTables("SystemTabela_Bairro")
                        If Not lResearchTables Then
                           S_ErroBox "Tabela não existe...", "A tabela Bairro não existe no banco de dados atual...", "Verificação de Tabelas..."
                           S_ButtonOnOff Me, tooButtom, StatusBarShotCut, lResearchTables
                           Exit Sub
                        End If
                        lResearchTables = F_ResearchTables("SystemTabela_Estado")
                        If Not lResearchTables Then
                           S_ErroBox "Tabela não existe...", "A tabela Estado não existe no banco de dados atual...", "Verificação de Tabelas..."
                           S_ButtonOnOff Me, tooButtom, StatusBarShotCut, lResearchTables
                           Exit Sub
                        End If
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                        Let SqlViewCep = "Select * From SystemTabela_Cep Where ((SystemTabela_Cep.FlagExclusao)=False) Order By SystemTabela_Cep.CodigoPostal"
                        Let SqlViewCidade = "Select SystemTabela_Cidade.ID_Cidade,SystemTabela_Cidade.Cidade From SystemTabela_Cidade Where ((SystemTabela_Cidade.FlagExclusao)=False) Order By SystemTabela_Cidade.Cidade"
                        Let SqlViewBairro = "Select SystemTabela_Bairro.ID_Bairro,SystemTabela_Bairro.Bairro From SystemTabela_Bairro Where ((SystemTabela_Bairro.FlagExclusao)=False) Order By SystemTabela_Bairro.Bairro"
                        Let SqlViewEstado = "Select SystemTabela_Estado.ID_Estado,SystemTabela_Estado.Sigla From SystemTabela_Estado Where ((SystemTabela_Estado.FlagExclusao)=False) Order By SystemTabela_Estado.Sigla"
                        
                        Set rstCep = CreateObject("ADODB.RecordSet")
                        Set rstCep.ActiveConnection = CnnConexao
                        rstCep.Open SqlViewCep, , adOpenKeyset, adCmdTable
                        
                        Set rstCidade = CreateObject("ADODB.RecordSet")
                        Set rstCidade.ActiveConnection = CnnConexao
                        rstCidade.Open SqlViewCidade, , adOpenKeyset, adCmdTable
                        
                        Set rstBairro = CreateObject("ADODB.RecordSet")
                        Set rstBairro.ActiveConnection = CnnConexao
                        rstBairro.Open SqlViewBairro, , adOpenKeyset, adCmdTable
                        
                        Set rstEstado = CreateObject("ADODB.RecordSet")
                        Set rstEstado.ActiveConnection = CnnConexao
                        rstEstado.Open SqlViewEstado, , adOpenKeyset, adCmdTable
        
        S_Message "Carregando Combo de Cidade..."
                        With rstCidade
                                If .EOF Then
                                   comCidade.DataArray = Empty
                                Else
                                   If .RecordCount > 0 Then .MoveFirst
                                   comCidade.DataArray = .GetRows(.RecordCount)
                                End If
                        End With
        
        S_Message "Carregando Combo de Bairro..."
                        With rstBairro
                                If .EOF Then
                                   comBairro.DataArray = Empty
                                Else
                                   If .RecordCount > 0 Then .MoveFirst
                                   comBairro.DataArray = .GetRows(.RecordCount)
                                End If
                        End With
        
        S_Message "Carregando Combo de Estados..."
                        With rstEstado
                                If .EOF Then
                                   comEstado.DataArray = Empty
                                Else
                                   If .RecordCount > 0 Then .MoveFirst
                                   comEstado.DataArray = .GetRows(.RecordCount)
                                End If
                        End With
        
        SSTabCep.Tab = 0
        butOK(0).Enabled = False
        butOK(1).Enabled = False
        fraCep(2).Enabled = False
        tooButtom.Buttons(5).Visible = False

        S_EndOFMessage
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
        
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
        
        If lResearchTables Then
           rstCep.Close
           Set rstCep = Nothing
           rstCidade.Close
           Set rstCidade = Nothing
           rstBairro.Close
           Set rstBairro = Nothing
           rstEstado.Close
           Set rstEstado = Nothing
        End If
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewCep_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewCep, ColumnHeader.Index - 1
End Sub

Private Sub ListViewCep_DblClick()
        Dim Criterio As String
        
        Let Criterio = "ID_Cep=" & Trim(Mid((ListViewCep.SelectedItem.Key), 4, Len(ListViewCep.SelectedItem.Key) - 3))
        
        If rstCep.RecordCount > 0 Then rstCep.MoveFirst
        rstCep.Find Criterio
        If Not rstCep.EOF Then SToLoad
End Sub

Private Sub SSTabCep_Click(PreviousTab As Integer)
        Select Case SSTabCep.Tab
               Case 0
                    tooButtom.Buttons(5).Visible = False
                    txtCep.SetFocus: S_Buttom "ON", True, Me
               Case 1
                    tooButtom.Buttons(5).Visible = False
                    txtPath.SetFocus: S_Buttom "CEPI", True, Me
               Case 2
                    tooButtom.Buttons(5).Visible = True
                    S_Message "Setando parametros do arquivo de inicialização..."
                    If Dir(App.Path & "\JJElevadores.ini") = vbNullString Then
                       If MsgBox("O arquivo de configuração do layout não existe.  Deseja Cria-lo ?", vbQuestion + vbYesNo, "Pedido de Criação do Arquivo de Configuração") = vbYes Then
                          SSaveLayOut
                          MsgBox "Inicializador de CEP criado com sucesso..."
                          Exit Sub
                       Else
                          S_ErroBox "Sem Inicialização...", "Sem o arquivo de configuração do layout sistema não pode carregar o perfil da tabela de cep.", "Inicializador..."
                          Exit Sub
                       End If
                    Else
                       SToLoadLayOut
                    End If
                    S_EndOFMessage
        End Select
End Sub

Private Sub txtCep_Change()
        butCep(0).Enabled = Len(txtCep.Text) > 0
End Sub

Private Sub txtCep_GotFocus()
        txtCep.SelLength = txtCep.MaxLength
        txtCep.BackColor = IniColorGoFocus
End Sub

Private Sub txtCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then butCep(0).SetFocus
End Sub

Private Sub txtCep_LostFocus()
        txtCep.BackColor = IniColorLostFocus
End Sub

Private Sub tooButtom_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keySair": SToExit
               Case "keyGravar": SSaveLayOut
               Case "keyConsulta": SConsultation
               Case "keyImportar": SToMatter
        End Select
End Sub

Private Sub txtEndereco_Change()
        butCep(1).Enabled = Len(txtEndereco.Text) > 0
End Sub

Private Sub txtPath_Change()
        If Trim(txtPath.Text) <> vbNullString Then
           butOK(0).Enabled = True
           butOK(1).Enabled = False
           fraCep(2).Enabled = True
        Else
           butOK(0).Enabled = True
           butOK(1).Enabled = False
           fraCep(2).Enabled = False
        End If
End Sub

Private Sub txtPath_GotFocus()
        txtPath.SelLength = txtPath.MaxLength
        txtPath.BackColor = IniColorGoFocus
End Sub

Private Sub txtPath_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then butOK(0).SetFocus
End Sub

Private Sub txtPath_LostFocus()
        txtPath.BackColor = IniColorLostFocus
End Sub

Private Sub txtPosicao_GotFocus(Index As Integer)
        txtPosicao(Index).SelLength = txtPosicao(Index).MaxLength
        txtPosicao(Index).BackColor = IniColorGoFocus
End Sub

Private Sub txtPosicao_KeyPress(Index As Integer, KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If Index < 13 Then
              txtPosicao(Index + 1).SetFocus
           Else
              ' carrega view do list
              Open txtPath.Text For Input Lock Read As #1
              Let xEndereco = vbNullString
              Let xCidade = vbNullString
              Let xBairro = vbNullString
              Let xEstado = vbNullString
              Let xLogradouro = vbNullString
              Let xComplemento = vbNullString
              Let xCep = vbNullString
             
              Line Input #1, LinhaCarregada
        
              Let xEndereco = Trim(Mid(LinhaCarregada, txtPosicao(0).Text, txtPosicao(1)))
              Let xCidade = Trim(Mid(LinhaCarregada, txtPosicao(2).Text, txtPosicao(3).Text))
              Let xBairro = Trim(Mid(LinhaCarregada, txtPosicao(4).Text, txtPosicao(5).Text))
              Let xComplemento = Trim(Mid(LinhaCarregada, txtPosicao(6).Text, txtPosicao(7)))
              Let xCep = Trim(Mid(LinhaCarregada, txtPosicao(10).Text, txtPosicao(11).Text))
              Let xLogradouro = Trim(Mid(LinhaCarregada, txtPosicao(8).Text, txtPosicao(9).Text))
              Let xEstado = Trim(Mid(LinhaCarregada, txtPosicao(12).Text, txtPosicao(13).Text))
              Close #1
              
              lisPosicao.Clear
              lisPosicao.AddItem "Endereco: " & xEndereco
              lisPosicao.AddItem "Cidade: " & xCidade
              lisPosicao.AddItem "Bairro: " & xBairro
              lisPosicao.AddItem "Complemento: " & xComplemento
              lisPosicao.AddItem "Cep: " & xCep
              lisPosicao.AddItem "Logradouro: " & xLogradouro
              lisPosicao.AddItem "Estado: " & xEstado
              
              If IniRegisterFieldLast Then
                 If MsgBox("Deseja efetuar a gravação ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Gravação...") = vbYes Then
                    SSaveLayOut
                    SSaveContinue
                 End If
              End If
           End If
        End If
End Sub

Private Sub txtPosicao_LostFocus(Index As Integer)
        txtPosicao(Index).BackColor = IniColorLostFocus
End Sub
