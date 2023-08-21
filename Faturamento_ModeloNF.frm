VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoModeloNF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Modelo da Nota Fiscal"
   ClientHeight    =   5085
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10425
   Icon            =   "Faturamento_ModeloNF.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   5085
   ScaleWidth      =   10425
   ShowInTaskbar   =   0   'False
   Begin TabDlg.SSTab SSTabModelosNF 
      Height          =   3855
      Left            =   0
      TabIndex        =   48
      Top             =   840
      Width           =   10400
      _ExtentX        =   18336
      _ExtentY        =   6800
      _Version        =   393216
      TabOrientation  =   1
      Tab             =   2
      TabHeight       =   706
      TabCaption(0)   =   "Modelo da NF"
      TabPicture(0)   =   "Faturamento_ModeloNF.frx":030A
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameModeloNF(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Definição dos Campos"
      TabPicture(1)   =   "Faturamento_ModeloNF.frx":0326
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameModeloNF(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Campos Livres"
      TabPicture(2)   =   "Faturamento_ModeloNF.frx":0342
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "FrameModeloNF(6)"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin VB.Frame FrameModeloNF 
         Height          =   3255
         Index           =   6
         Left            =   120
         TabIndex        =   82
         Top             =   120
         Width           =   10215
         Begin VB.TextBox txtCampo 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1080
            MaxLength       =   50
            TabIndex        =   27
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   240
            Width           =   8295
         End
         Begin VB.TextBox txtLarguraCL 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   5
            TabIndex        =   30
            Text            =   "000"
            ToolTipText     =   "Informe o código do CFOP"
            Top             =   1320
            Width           =   1815
         End
         Begin VB.TextBox txtLinhaCL 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   30
            TabIndex        =   29
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   960
            Width           =   1815
         End
         Begin VB.TextBox txtMascaraCL 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   20
            TabIndex        =   32
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   2040
            Width           =   1815
         End
         Begin VB.TextBox txtColunaCL 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   30
            TabIndex        =   28
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   600
            Width           =   1815
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   3
            Left            =   2520
            Picture         =   "Faturamento_ModeloNF.frx":035E
            Style           =   1  'Graphical
            TabIndex        =   90
            Top             =   1680
            Width           =   375
         End
         Begin VB.Frame FrameModeloNF 
            Caption         =   "Configuração para o Campo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Index           =   8
            Left            =   3000
            TabIndex        =   85
            Top             =   600
            Width           =   3855
            Begin VB.CheckBox chkImprimirCL 
               Caption         =   "Imprimir este campo ?"
               Height          =   195
               Left            =   120
               TabIndex        =   98
               Top             =   2280
               Value           =   1  'Checked
               Width           =   3615
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Alinhamento:"
               Height          =   1095
               Index           =   12
               Left            =   120
               TabIndex        =   89
               Top             =   240
               Width           =   1815
               Begin VB.OptionButton OptionAlinhamentoCL 
                  Caption         =   "D&ireita"
                  Height          =   255
                  Index           =   2
                  Left            =   320
                  TabIndex        =   38
                  Top             =   720
                  Width           =   1335
               End
               Begin VB.OptionButton OptionAlinhamentoCL 
                  Caption         =   "C&entro"
                  Height          =   255
                  Index           =   1
                  Left            =   320
                  TabIndex        =   37
                  Top             =   480
                  Width           =   1335
               End
               Begin VB.OptionButton OptionAlinhamentoCL 
                  Caption         =   "&Esquerda"
                  Height          =   255
                  Index           =   0
                  Left            =   320
                  TabIndex        =   36
                  Top             =   240
                  Width           =   1335
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Negrito"
               Height          =   855
               Index           =   11
               Left            =   2040
               TabIndex        =   88
               Top             =   1340
               Width           =   1695
               Begin VB.OptionButton OptionNegritoCL 
                  Caption         =   "&Não"
                  Height          =   195
                  Index           =   1
                  Left            =   720
                  TabIndex        =   45
                  Top             =   480
                  Width           =   855
               End
               Begin VB.OptionButton OptionNegritoCL 
                  Caption         =   "&Sim"
                  Height          =   195
                  Index           =   0
                  Left            =   720
                  TabIndex        =   44
                  Top             =   240
                  Width           =   855
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Seção:"
               Height          =   1095
               Index           =   10
               Left            =   2040
               TabIndex        =   87
               Top             =   240
               Width           =   1695
               Begin VB.OptionButton OptionSecaoCL 
                  Caption         =   "&Cabeçalho"
                  Height          =   195
                  Index           =   0
                  Left            =   240
                  TabIndex        =   39
                  Top             =   240
                  Width           =   1335
               End
               Begin VB.OptionButton OptionSecaoCL 
                  Caption         =   "&Detalhe"
                  Height          =   195
                  Index           =   1
                  Left            =   240
                  TabIndex        =   40
                  Top             =   480
                  Width           =   1335
               End
               Begin VB.OptionButton OptionSecaoCL 
                  Caption         =   "&Rodapé"
                  Height          =   195
                  Index           =   2
                  Left            =   240
                  TabIndex        =   41
                  Top             =   720
                  Width           =   1335
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Quebra da Linha:"
               Height          =   855
               Index           =   9
               Left            =   120
               TabIndex        =   86
               Top             =   1340
               Width           =   1815
               Begin VB.OptionButton OptionQuebraLinhaCL 
                  Caption         =   "&Sim"
                  Height          =   255
                  Index           =   0
                  Left            =   960
                  TabIndex        =   42
                  Top             =   240
                  Width           =   735
               End
               Begin VB.OptionButton OptionQuebraLinhaCL 
                  Caption         =   "&Não"
                  Height          =   255
                  Index           =   1
                  Left            =   960
                  TabIndex        =   43
                  Top             =   480
                  Width           =   735
               End
            End
         End
         Begin VB.Frame Frame2 
            Height          =   735
            Left            =   120
            TabIndex        =   83
            Top             =   2360
            Width           =   2775
            Begin VB.TextBox txtTituloCL 
               BackColor       =   &H00FFFFFF&
               Height          =   300
               Left            =   795
               MaxLength       =   50
               TabIndex        =   33
               ToolTipText     =   "Informe a descrição resumida do CFOP."
               Top             =   120
               Width           =   1815
            End
            Begin VB.OptionButton OptionAlinhamentoTituloCL 
               Caption         =   "Esquerda"
               Height          =   255
               Index           =   0
               Left            =   315
               TabIndex        =   34
               Top             =   420
               Width           =   1095
            End
            Begin VB.OptionButton OptionAlinhamentoTituloCL 
               Caption         =   "Direita"
               Height          =   255
               Index           =   1
               Left            =   1515
               TabIndex        =   35
               Top             =   420
               Width           =   1095
            End
            Begin VB.Label labTitulo 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Títulos:"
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
               TabIndex        =   84
               ToolTipText     =   "Descrição por extenso da CFOP..."
               Top             =   120
               Width           =   645
            End
         End
         Begin MSComctlLib.ListView ListViewCamposCL 
            Height          =   2415
            Left            =   6840
            TabIndex        =   46
            ToolTipText     =   "Grade de visualização de Registros..."
            Top             =   720
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   4260
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   0
            BackColor       =   14737632
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin SimpleCombo.Combo ComboFonteCL 
            Height          =   315
            Left            =   1080
            TabIndex        =   31
            Top             =   1680
            Width           =   1455
            _ExtentX        =   2566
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
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Largura:"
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
            Index           =   21
            Left            =   315
            TabIndex        =   96
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Linha:"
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
            Index           =   20
            Left            =   525
            TabIndex        =   95
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   960
            Width           =   525
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Coluna:"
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
            Left            =   375
            TabIndex        =   94
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   630
            Width           =   675
         End
         Begin VB.Image Image3 
            Height          =   480
            Left            =   9645
            Picture         =   "Faturamento_ModeloNF.frx":0448
            Top             =   165
            Width           =   480
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Campo:"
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
            Left            =   240
            TabIndex        =   93
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   270
            Width           =   810
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fonte:"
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
            Left            =   495
            TabIndex        =   92
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1680
            Width           =   555
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Mascara:"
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
            Left            =   210
            TabIndex        =   91
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   2040
            Width           =   840
         End
      End
      Begin VB.Frame FrameModeloNF 
         Height          =   3255
         Index           =   1
         Left            =   -74880
         TabIndex        =   64
         Top             =   120
         Width           =   10215
         Begin VB.Frame Frame1 
            Height          =   735
            Left            =   120
            TabIndex        =   80
            Top             =   2360
            Width           =   2775
            Begin VB.OptionButton OptionAlinhamentoTitulo 
               Caption         =   "Direita"
               Height          =   255
               Index           =   1
               Left            =   1515
               TabIndex        =   16
               Top             =   420
               Width           =   1095
            End
            Begin VB.OptionButton OptionAlinhamentoTitulo 
               Caption         =   "Esquerda"
               Height          =   255
               Index           =   0
               Left            =   315
               TabIndex        =   15
               Top             =   420
               Width           =   1095
            End
            Begin VB.TextBox txtTitulo 
               BackColor       =   &H00FFFFFF&
               Height          =   300
               Left            =   795
               MaxLength       =   50
               TabIndex        =   14
               ToolTipText     =   "Informe a descrição resumida do CFOP."
               Top             =   120
               Width           =   1815
            End
            Begin VB.Label labTitulo 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Títulos:"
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
               Left            =   120
               TabIndex        =   81
               ToolTipText     =   "Descrição por extenso da CFOP..."
               Top             =   120
               Width           =   645
            End
         End
         Begin VB.Frame FrameModeloNF 
            Caption         =   "Configuração para o Campo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Index           =   7
            Left            =   3000
            TabIndex        =   74
            Top             =   600
            Width           =   3855
            Begin VB.CheckBox chkImprimir 
               Caption         =   "Imprimir este campo ?"
               Height          =   195
               Left            =   120
               TabIndex        =   97
               Top             =   2280
               Value           =   1  'Checked
               Width           =   3615
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Quebra da Linha:"
               Height          =   855
               Index           =   4
               Left            =   120
               TabIndex        =   78
               Top             =   1340
               Width           =   1815
               Begin VB.OptionButton OptionQuebraLinha 
                  Caption         =   "&Não"
                  Height          =   255
                  Index           =   1
                  Left            =   960
                  TabIndex        =   79
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   735
               End
               Begin VB.OptionButton OptionQuebraLinha 
                  Caption         =   "&Sim"
                  Height          =   255
                  Index           =   0
                  Left            =   960
                  TabIndex        =   24
                  Top             =   240
                  Width           =   735
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Seção:"
               Height          =   1095
               Index           =   3
               Left            =   2040
               TabIndex        =   77
               Top             =   240
               Width           =   1695
               Begin VB.OptionButton OptionSecao 
                  Caption         =   "&Rodapé"
                  Height          =   195
                  Index           =   2
                  Left            =   240
                  TabIndex        =   22
                  Top             =   720
                  Width           =   1335
               End
               Begin VB.OptionButton OptionSecao 
                  Caption         =   "&Detalhe"
                  Height          =   195
                  Index           =   1
                  Left            =   240
                  TabIndex        =   21
                  Top             =   480
                  Width           =   1335
               End
               Begin VB.OptionButton OptionSecao 
                  Caption         =   "&Cabeçalho"
                  Height          =   195
                  Index           =   0
                  Left            =   240
                  TabIndex        =   20
                  Top             =   240
                  Width           =   1335
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Negrito"
               Height          =   855
               Index           =   5
               Left            =   2040
               TabIndex        =   76
               Top             =   1340
               Width           =   1695
               Begin VB.OptionButton OptionNegrito 
                  Caption         =   "&Sim"
                  Height          =   195
                  Index           =   0
                  Left            =   720
                  TabIndex        =   25
                  Top             =   240
                  Width           =   855
               End
               Begin VB.OptionButton OptionNegrito 
                  Caption         =   "&Não"
                  Height          =   195
                  Index           =   1
                  Left            =   720
                  TabIndex        =   26
                  Top             =   480
                  Value           =   -1  'True
                  Width           =   855
               End
            End
            Begin VB.Frame FrameModeloNF 
               Caption         =   "Alinhamento:"
               Height          =   1095
               Index           =   2
               Left            =   120
               TabIndex        =   75
               Top             =   240
               Width           =   1815
               Begin VB.OptionButton OptionAlinhamento 
                  Caption         =   "&Esquerda"
                  Height          =   255
                  Index           =   0
                  Left            =   320
                  TabIndex        =   17
                  Top             =   240
                  Value           =   -1  'True
                  Width           =   1335
               End
               Begin VB.OptionButton OptionAlinhamento 
                  Caption         =   "C&entro"
                  Height          =   255
                  Index           =   1
                  Left            =   320
                  TabIndex        =   18
                  Top             =   480
                  Width           =   1335
               End
               Begin VB.OptionButton OptionAlinhamento 
                  Caption         =   "D&ireita"
                  Height          =   255
                  Index           =   2
                  Left            =   320
                  TabIndex        =   19
                  Top             =   720
                  Width           =   1335
               End
            End
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   6
            Left            =   9000
            Picture         =   "Faturamento_ModeloNF.frx":0D12
            Style           =   1  'Graphical
            TabIndex        =   73
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   4
            Left            =   2520
            Picture         =   "Faturamento_ModeloNF.frx":0DFC
            Style           =   1  'Graphical
            TabIndex        =   72
            Top             =   1680
            Width           =   375
         End
         Begin VB.TextBox txtColuna 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   30
            TabIndex        =   9
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   600
            Width           =   1815
         End
         Begin SimpleCombo.Combo ComboCampo 
            Height          =   315
            Left            =   1080
            TabIndex        =   8
            Top             =   240
            Width           =   7935
            _ExtentX        =   13996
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
         Begin VB.TextBox txtMascara 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   20
            TabIndex        =   13
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   2040
            Width           =   1815
         End
         Begin VB.TextBox txtLinha 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   30
            TabIndex        =   10
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   960
            Width           =   1815
         End
         Begin VB.TextBox txtLargura 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1080
            MaxLength       =   5
            TabIndex        =   11
            Text            =   "000"
            ToolTipText     =   "Informe o código do CFOP"
            Top             =   1320
            Width           =   1815
         End
         Begin MSComctlLib.ListView ListViewCampos 
            Height          =   2415
            Left            =   6840
            TabIndex        =   65
            ToolTipText     =   "Grade de visualização de Registros..."
            Top             =   720
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   4260
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   0
            BackColor       =   14737632
            BorderStyle     =   1
            Appearance      =   1
            NumItems        =   0
         End
         Begin SimpleCombo.Combo ComboFontes 
            Height          =   315
            Left            =   1080
            TabIndex        =   12
            Top             =   1680
            Width           =   1455
            _ExtentX        =   2566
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
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Mascara:"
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
            Left            =   210
            TabIndex        =   71
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   2040
            Width           =   840
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fonte:"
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
            Index           =   16
            Left            =   495
            TabIndex        =   70
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1680
            Width           =   555
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Campo:"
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
            Left            =   240
            TabIndex        =   69
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   270
            Width           =   810
         End
         Begin VB.Image Image2 
            Height          =   480
            Left            =   9645
            Picture         =   "Faturamento_ModeloNF.frx":0EE6
            Top             =   165
            Width           =   480
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Coluna:"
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
            Left            =   375
            TabIndex        =   68
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   630
            Width           =   675
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Linha:"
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
            Left            =   525
            TabIndex        =   67
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   960
            Width           =   525
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Largura:"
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
            Left            =   315
            TabIndex        =   66
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1320
            Width           =   735
         End
      End
      Begin VB.Frame FrameModeloNF 
         Height          =   3255
         Index           =   0
         Left            =   -74880
         TabIndex        =   49
         Top             =   120
         Width           =   10215
         Begin VB.TextBox txtDescricao 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   50
            TabIndex        =   1
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   600
            Width           =   1815
         End
         Begin VB.PictureBox PictureBg 
            BackColor       =   &H0000FF00&
            Height          =   375
            Left            =   0
            ScaleHeight     =   315
            ScaleWidth      =   915
            TabIndex        =   54
            Top             =   600
            Visible         =   0   'False
            Width           =   975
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
            Left            =   120
            MaxLength       =   20
            TabIndex        =   53
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtCodigo 
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   10
            TabIndex        =   0
            ToolTipText     =   "Informe o código do CFOP"
            Top             =   240
            Width           =   1815
         End
         Begin VB.TextBox txtIDModeloNF 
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
            Left            =   0
            Locked          =   -1  'True
            MaxLength       =   40
            TabIndex        =   52
            Top             =   1680
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.TextBox txtLinhaPorPaginas 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   3
            TabIndex        =   2
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   960
            Width           =   1815
         End
         Begin VB.TextBox txtLinhasDeDetalhes 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   3
            TabIndex        =   3
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   1320
            Width           =   1815
         End
         Begin VB.TextBox txtItensDaNota 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   3
            TabIndex        =   4
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   1680
            Width           =   1815
         End
         Begin VB.TextBox txtEspacamentoDeLinha 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   2400
            MaxLength       =   3
            TabIndex        =   7
            Text            =   "000"
            ToolTipText     =   "Informe a descrição resumida do CFOP."
            Top             =   2760
            Width           =   1815
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   0
            Left            =   3840
            Picture         =   "Faturamento_ModeloNF.frx":11F0
            Style           =   1  'Graphical
            TabIndex        =   51
            Top             =   2040
            Width           =   375
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H0000C0C0&
            Height          =   300
            Index           =   1
            Left            =   3840
            Picture         =   "Faturamento_ModeloNF.frx":12DA
            Style           =   1  'Graphical
            TabIndex        =   50
            Top             =   2400
            Width           =   375
         End
         Begin SimpleCombo.Combo ComboFonteDoDetalhe 
            Height          =   315
            Left            =   2400
            TabIndex        =   6
            Top             =   2400
            Width           =   1455
            _ExtentX        =   2566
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
         Begin SimpleCombo.Combo ComboFontesDaNota 
            Height          =   315
            Left            =   2400
            TabIndex        =   5
            Top             =   2040
            Width           =   1455
            _ExtentX        =   2566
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
         Begin MSComctlLib.ListView ListViewModeloNF 
            Height          =   2895
            Left            =   4320
            TabIndex        =   55
            ToolTipText     =   "Grade de visualização de Registros..."
            Top             =   240
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   5106
            View            =   3
            LabelEdit       =   1
            Sorted          =   -1  'True
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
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
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fontes da Nota:"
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
            Left            =   930
            TabIndex        =   63
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   2070
            Width           =   1425
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Itens da Nota [IN]:"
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
            Left            =   765
            TabIndex        =   62
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1710
            Width           =   1590
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Linhas de Detalhes [LD]:"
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
            Left            =   165
            TabIndex        =   61
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   1350
            Width           =   2190
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Linhas por páginas [LP]:"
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
            Left            =   195
            TabIndex        =   60
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   990
            Width           =   2160
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição:"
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
            Left            =   1380
            TabIndex        =   59
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   630
            Width           =   975
         End
         Begin VB.Image Image1 
            Height          =   480
            Left            =   9600
            Picture         =   "Faturamento_ModeloNF.frx":13C4
            Top             =   120
            Width           =   510
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Código do Modelo:"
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
            Left            =   360
            TabIndex        =   58
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   270
            Width           =   1995
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fontes do Detalhe:"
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
            Left            =   660
            TabIndex        =   57
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   2430
            Width           =   1695
         End
         Begin VB.Label labTitulo 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Espaçamento de Linhas:"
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
            Left            =   135
            TabIndex        =   56
            ToolTipText     =   "Descrição por extenso da CFOP..."
            Top             =   2790
            Width           =   2220
         End
      End
   End
   Begin MSComctlLib.ImageList imaMenuLocal 
      Left            =   8160
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   10
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":17CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":1C22
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":7ECA
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":831E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":A45A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":AD36
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":B18A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":B5DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":BA32
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Faturamento_ModeloNF.frx":BE86
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar ToolBarMenu 
      Align           =   1  'Align Top
      Height          =   840
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   1482
      ButtonWidth     =   1508
      ButtonHeight    =   1429
      Appearance      =   1
      Style           =   1
      ImageList       =   "imaMenuLocal"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   13
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Primeira"
            Key             =   "keyFirst"
            Object.ToolTipText     =   "Navega para a primeira Condição de Pagamento.  [Page Up]"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Anterior"
            Key             =   "keyPreviuos"
            Object.ToolTipText     =   "Navega para a Condição de Pagamento anterior.  [Home]"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Próxima"
            Key             =   "keyNext"
            Object.ToolTipText     =   "Navega para a próxima Condição de Pagamento.  [End]"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Última"
            Key             =   "keyLast"
            Object.ToolTipText     =   "Navega para a última Condição de Pagamento.  [Page Down]"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Relatório"
            Key             =   "keyReport"
            Object.ToolTipText     =   "Listagem das Condições de Pagamento. [F4]."
            ImageIndex      =   10
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Pesquisar"
            Key             =   "keySearch"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excluir"
            Key             =   "keyExclude"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.   [F6]"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Gravar"
            Key             =   "keySave"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Novo"
            Key             =   "keyNew"
            Object.ToolTipText     =   "Limpa os campos para uma nova Condição de Pagamento.  [F8]"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Sair"
            Key             =   "keyExit"
            Object.ToolTipText     =   "Sair da (Tabela) Condição de Pagamento.  [ESC]"
            ImageIndex      =   1
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.StatusBar StatusBarShotCut 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   47
      Top             =   4710
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_ModeloNF.frx":11AAA
            Text            =   "F5_Pesquisar"
            TextSave        =   "F5_Pesquisar"
            Object.ToolTipText     =   "Pesquisar nas Condições de Pagamento.  [F5]"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_ModeloNF.frx":12386
            Text            =   "F6_Excluir"
            TextSave        =   "F6_Excluir"
            Object.ToolTipText     =   "Excluir uma Condição de Pagamento.  [F6]"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_ModeloNF.frx":144C2
            Text            =   "F7_Gravar"
            TextSave        =   "F7_Gravar"
            Object.ToolTipText     =   "Gravar e/ou Alterar uma Condição de Pagamento.  [F7]"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2822
            MinWidth        =   2822
            Picture         =   "Faturamento_ModeloNF.frx":14916
            Text            =   "F8_Incluir"
            TextSave        =   "F8_Incluir"
            Object.ToolTipText     =   "Limpar os campos para uma nova Condição de Pagamento.  [F8]"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Picture         =   "Faturamento_ModeloNF.frx":1ABBE
            Text            =   "Esc_Sair"
            TextSave        =   "Esc_Sair"
            Object.ToolTipText     =   "Sair da (Tabela) Condições de Pagamento.  [ESC]"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
            Picture         =   "Faturamento_ModeloNF.frx":1B012
            Object.ToolTipText     =   "Condição de Pagamento atual. / Quantidade de Condições de Pagamento."
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FaturamentoModeloNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'Dim rstModeloNF As New ADODB.Recordset
'Dim SqlViewModeloNF As String
'
'Dim lSave As Boolean
'Dim lResearchTables As Boolean
'Dim pRecordCountActual
'Dim LiModeloNFID As ListItem
'Dim CountControl As Integer
'Dim VersaoWin As String
'
'Private Sub SToReport()
'          S_Reports "rptFAT_ModeloDeNF.rpt", "Faturamento_ModeloNF", cOpcaoDireta, IIf(Trim(txtIDModeloNF.Text) = vbNullString, 0, txtIDModeloNF.Text)
'          S_EndOFMessage
'End Sub
'
'Private Sub SToKeyPress()
'        Select Case Screen.ActiveControl.Name
'               Case "ComboFontesDaNota": butTable(0).Value = True
'               Case "ComboFonteDoDetalhe": butTable(1).Value = True
'        End Select
'End Sub
'
'Private Sub SPosicionamento()
'         With rstModeloNF
'              If Not .BOF Or Not .EOF Then
'                If IniPositioningFirstRegister Then
'                   If .RecordCount > 0 Then .MoveFirst: SToLoad
'                ElseIf IniPositioningLastRegister Then
'                       If .RecordCount > 0 Then .MoveLast: SToLoad
'                Else
'                   SToNew
'                End If
'              End If
'        End With
'End Sub
'
'Private Sub SViewModeloNF()
'        Dim Criterio As String
'
'        With ListViewModeloNF
'             Let Criterio = "ID_Modelo=" & Trim(Mid((.SelectedItem.Key), 4, Len(.SelectedItem.Key) - 3))
'        End With
'
'        With rstModeloNF
'               If .RecordCount > 0 Then .MoveFirst
'               .Find Criterio
'               If Not .EOF Then SToLoad
'        End With
'End Sub
'
'Private Sub SToExit()
'          Unload Me
'End Sub
'
'Private Sub SListViewModeloNF()
'        S_Message "Carregando Consulta..."
'                  Dim rstListViewModeloNF As New ADODB.Recordset
'                  Dim SqlViewListViewModeloNF As String
'
'                  Let SqlViewListViewModeloNF = "SPListView_ModeloDaNotaFiscal"
'                  Set rstListViewModeloNF = CreateObject("ADODB.RecordSet")
'                  Set rstListViewModeloNF.ActiveConnection = CnnConexao
'                  rstListViewModeloNF.Open SqlViewListViewModeloNF, , adOpenForwardOnly, adLockReadOnly
'
'        S_Message "Carga de registro..."
'                  With rstListViewModeloNF
'                       S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
'                       If .RecordCount > 0 Then
'                          .MoveLast: .MoveFirst
'                          Do While Not .EOF
'                                   Set LiModeloNFID = ListViewModeloNF.ListItems.Add(, "ID" & Str(!ID_Modelo), !ID_Modelo)
'                                   LiModeloNFID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                                   LiModeloNFID.SubItems(2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                                   LiModeloNFID.SubItems(3) = IIf(IsNull(!LinhaPorPaginas), vbNullString, !LinhaPorPaginas)
'                                   LiModeloNFID.SubItems(4) = IIf(IsNull(!LinhasDeDetalhes), vbNullString, !LinhasDeDetalhes)
'                                   LiModeloNFID.SubItems(5) = IIf(IsNull(!ItensDaNota), vbNullString, !ItensDaNota)
'
'                                   .MoveNext
'                           Loop
'                        End If
'                   End With
'
'        rstListViewModeloNF.Close
'        Set rstListViewModeloNF = Nothing
'        S_ListViewColor Me, ListViewModeloNF, PictureBg
'        S_EndOFMessage
'End Sub
'
'Private Sub SToFirstRegister()
'         if F_MoveRegister( rstModeloNF, MOVE_FIRST, Me
'        SToLoad
'End Sub
'
'Private Sub SToPreviousRegister()
'         if F_MoveRegister( rstModeloNF, MOVE_PREVIOUS, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToNextRegister()
'         if F_MoveRegister( rstModeloNF, MOVE_NEXT, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToLastRegister()
'         if F_MoveRegister( rstModeloNF, MOVE_LAST, Me) Then SToLoad
'        SToLoad
'End Sub
'
'Private Sub SToSearch()
'        With ToolsSensitiveSearch
'               .PassVarWhoParameters = "Faturamento_ModeloNF|ID_Modelo/Descricao/LinhaPorPaginas/LinhasDeDetalhes|ID_Modelo/Descrição/LP/LD|0|2"
'               .PassVarWhoField = "txtAutomatico"
'               .PassVarWhoForm = Me.Name
'               .Show
'        End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub SToExclude()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToExclude
'        End If
'
'        If Trim(txtIDCFOP.Text) = vbNullString Then
'           S_ErroBox "Sem Modelo ativo...", _
'                     "Para poder excluir é necessário que o Modelo da NF esteja ativa em tela.", _
'                     "Exclusão cancelada..."
'           GoTo GoSToExcluse
'        End If
'
'        If MsgBox("Deseja realmente Excluir esta Condições de Pagamento ?", _
'                      vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
'                      "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
'
'        S_Message "Excluindo registro..."
'                        If F_ExcludeRegister("Faturamento_ModeloNF", txtIDModeloNF.Text, "Modelo") Then
'                           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
'                           SToNew
'                        Else
'                           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
'                        End If
'                        SListViewCFOP
'
'GoSToExcluse:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToExclude:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToSave()
'        If IniToEnvironmentTratamentoDeErros Then
'           'on error GoTo 0
'        Else
'           'on error GoTo errGoSToSave
'        End If
'
'        S_Message "Consistindo  dados para gravação..."
'                    If Not FModeloNF("Descricao") Then Exit Sub
'
'        S_Message "Gravando..."
'                    With rstModeloNF
'                           If Trim(txtIDModeloNF.Text) = vbNullString Then
'                               .AddNew
'                           Else
'                                .Find "ID_Modelo=" & txtIDModeloNF.Text, , adSearchBackward
'                                If Not rstModeloNF.EOF Then
'                                   If MsgBox("Modelo da NF já existe, Deseja altera-lo ?", _
'                                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
'                                             "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
'                                Else
'                                    .AddNew
'                                End If
'                            End If
'
'                            !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, Null, txtCodigo.Text)
'                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
'                            !LinhaPorPaginas = IIf(Trim(txtLinhaPorPaginas.Text) = vbNullString, Null, txtLinhaPorPaginas.Text)
'                            !LinhasDeDetalhes = IIf(Trim(txtLinhasDeDetalhes.Text) = vbNullString, Null, txtLinhasDeDetalhes.Text)
'                            !ItensDaNota = IIf(Trim(txtItensDaNota.Text) = vbNullString, "0", txtItensDaNota.Text)
'                            !ID_FontesDaNota = ComboFontesDaNota.ID
'                            !ID_FontesDoDetalhe = ComboFonteDoDetalhe.ID
'                            !EspacamentoDeLInhas = IIf(Trim(txtEspacamentoDeLinha.Text) = vbNullString, "0", txtEspacamentoDeLinha.Text)
'                            If IsNull(!DataCadastro) Then !DataCadastro = Date
'                            .Update
'
'                            SPosicionamento
'                   End With
'
'        SListViewModeloNF
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'
'GoSToSave:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToSave:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToSave", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToNew()
'        Dim Controles As Control
'
'        If IniToEnvironmentTratamentoDeErros Then
'           ''on error GoTo 0
'        Else
'           ''on error GoTo errGoSToNew
'        End If
'
'        S_Message "Limpando campos para novas entradas..."
'                        For Each Controles In Me.Controls
'                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
'                             If TypeOf Controles Is Combo Then Controles.ID = 0
'                        Next
'                        txtCodigo.SetFocus
'
'        Let lSave = False: S_Buttom "IO", lSave, Me
'        Let pRecordCountActual = rstModeloNF.RecordCount
'        S_ShotCutKey IniToShowBarOfShortcut, rstModeloNF.AbsolutePosition, rstModeloNF.RecordCount, Me
'
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToNew:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToNew", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub SToLoad()
'           If IniToEnvironmentTratamentoDeErros Then
'              'on error GoTo 0
'           Else
'              'on error GoTo errGoSToLoad
'           End If
'
'        SToNew
'
'        With rstModeloNF
'               If .BOF Then GoTo GoSToLoad
'               If .EOF Then GoTo GoSToLoad
'
'               S_Message "Carregando do informação do banco de dados..."
'                          txtIDModeloNF.Text = !ID_Modelo
'                          txtCodigo.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
'                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
'                          txtLinhaPorPaginas.Text = IIf(IsNull(!LinhaPorPaginas), vbNullString, !LinhaPorPaginas)
'                          txtLinhasDeDetalhes.Text = IIf(IsNull(!LinhasDeDetalhes), vbNullString, !LinhasDeDetalhes)
'                          txtItensDaNota.Text = IIf(IsNull(!ItensDaNota), vbNullString, !ItensDaNota)
'                          ComboFontesDaNota.ID = IIf(IsNull(!ID_FontesDaNota), 0, !ID_FontesDaNota)
'                          ComboFonteDoDetalhe.ID = IIf(IsNull(!ID_FontesDoDetalhe), 0, !ID_FontesDoDetalhe)
'                          txtEspacamentoDeLinha.Text = IIf(IsNull(!EspacamentoDeLInhas), vbNullString, !EspacamentoDeLInhas)
'
'                          S_ShotCutKey IniToShowBarOfShortcut, .AbsolutePosition, .RecordCount, Me
'        End With
'
'GoSToLoad:
'        S_EndOFMessage
'        Exit Sub
'
'errGoSToLoad:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Function FModeloNF(Aba As String)
'        Dim Flag As Boolean
'        Let Flag = True
'
'        S_Message "Consistencia dos dados..."
'        Select Case Aba
'               Case "Codigo"
'                    If Trim(txtCodigo.Text) = vbNullString Then
'                       S_ErroBox "O código do Modelo da NF não foi preenchido...", _
'                                 "Informe o código do Modelo que deseja.", _
'                                 "Validação de Campo - Código do Modelo."
'                       Flag = False
'                    End If
'               Case "Descricao"
'                    If Trim(txtDescricao.Text) = vbNullString Then
'                       S_ErroBox "A Descrição não foi preenchida...", _
'                                 "Informe uma Descrição.", _
'                                 "Validação de Campo - Descrição."
'                       Flag = False
'                    End If
'        End Select
'
'        If Not Flag Then
'           Select Case Aba
'                  Case "Codigo": txtCodigo.SetFocus
'                  Case "Descricao": txtDescricao.SetFocus
'           End Select
'        End If
'
'        FModeloNF = Flag
'        S_EndOFMessage
'End Function
'
'Private Sub butTable_Click(Index As Integer)
''        With ToolsSensitiveSearch
''             Select Case Index
''                    Case 0
''                        .PassVarWhoParameters = "SystemTabelaCbo_TipoDeDocumento|ID_TipoDocumento/Descricao|ID_TipoDocumento/Descrição|0|2"
''                        .PassVarWhoField = "ComboTipoDocumento"
''                    Case 1
''                        .PassVarWhoParameters = "SystemTabelaCbo_DataVencimento|ID_DataVencimento/Descricao|ID_DataVencimento/Descrição|0|2"
''                        .PassVarWhoField = "ComboDataVencimento"
''              End Select
''              .PassVarWhoForm = Me.Name
''              .Show
''        End With
'
'        S_EndOFMessage
'End Sub
'
'Private Sub Combo5_Click()
'
'End Sub
'
'Private Sub chkImprimir_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           With SSTabModelosNF
'                .Tab = .Tab + 1
'                txtCampo.SetFocus
'           End With
'        End If
'End Sub
'
'Private Sub chkImprimirCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If IniRegisterFieldLast Then SToSave
'        End If
'End Sub
'
'Private Sub ComboCampo_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub ComboCampo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtColuna.SetFocus
'        End If
'End Sub
'
'Private Sub ComboFonteCL_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub ComboFonteCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtMascaraCL.SetFocus
'        End If
'End Sub
'
'Private Sub ComboFonteDoDetalhe_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub ComboFonteDoDetalhe_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtEspacamentoDeLinha.SetFocus
'        End If
'End Sub
'
'Private Sub ComboFontes_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub ComboFontes_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtMascara.Set
'        End If
'End Sub
'
'Private Sub ComboFontesDaNota_GotFocus()
'       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
'End Sub
'
'Private Sub ComboFontesDaNota_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           ComboFonteDoDetalhe.SetFocus
'        End If
'End Sub
'
'Private Sub Form_KeyPress(KeyAscii As Integer)
'        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
'        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
'        Let lSave = True
'End Sub
'
'Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
'        If IniRegisterSuportShortcutKey Then
'           Select Case KeyCode
'                  Case vbKeyF3: SToKeyPress
'                  Case vbKeyF4: SToReport
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
'                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
'                  Case vbKeyEscape: SToExit
'                  Case vbKeyControl
'                          Let CountControl = CountControl + 1
'                          Select Case CountControl
'                                    Case 0: txtCodigo.SetFocus
'                                    Case 1: ListViewModeloNF.SetFocus
'                                    Case Else
'                                           Let CountControl = 0
'                                           txtCodigo.SetFocus
'                          End Select
'           End Select
'        End If
'End Sub
'
'Private Sub Form_Load()
'        If IniToEnvironmentTratamentoDeErros Then
'           '''on error GoTo 0
'        Else
'           '''on error GoTo errGoForm_Load
'        End If
'
'        S_Message "Janela do Modelo da Nota Fiscal."
'                  Let VersaoWin = "V1.0.0.1 - Modelo da Nota Fiscal"
'                  S_CenterFormsSon HBSLoc, Me, 800
'                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'                  Me.Caption = VersaoWin
'                  Show
'
'        S_Message "Configurar os botões"
'                  With ToolBarMenu
'                       .Buttons(1).Caption = "Primeiro": .Buttons(1).ToolTipText = "Navegar para o Primeiro Modelo. [Shift + PageUp]"
'                       .Buttons(2).Caption = "Anterior": .Buttons(2).ToolTipText = "Navegar para o Modelo Anterior. [Shift + Home]"
'                       .Buttons(3).Caption = "Próximo": .Buttons(3).ToolTipText = "Navegar para o Próximo Modelo. [Shift + End]"
'                       .Buttons(4).Caption = "Último": .Buttons(4).ToolTipText = "Navegar para o Último Modelo. [Shift + PageDown]"
'
'                       .Buttons(6).Caption = "Relatório": .Buttons(6).ToolTipText = "Listagem de todos os Modelos. [F4]"
'                       .Buttons(8).Caption = "Pesquisa": .Buttons(8).ToolTipText = "Pesquisa Modelos. [F5]"
'                       .Buttons(10).Caption = "Excluir": .Buttons(10).ToolTipText = "Excluir o Modelo. [F6]"
'                       .Buttons(11).Caption = "Gravar": .Buttons(11).ToolTipText = "Grava/Altera o Modelo atual. [F7]"
'                       .Buttons(12).Caption = "Novo": .Buttons(12).ToolTipText = "Limpa os campos para um novo Modelo. [F8]"
'                       .Buttons(13).Caption = "Sair": .Buttons(13).ToolTipText = "Sair do Cadastro de Modelo de Nota Fiscal. [Esc]"
'                  End With
'
'                  With StatusBarShotCut
'                       .Panels(1).Text = "F5_Pesquisar": .Panels(1).ToolTipText = "Pesquisa Modelos."
'                       .Panels(2).Text = "F6_Excluir": .Panels(2).ToolTipText = "Excluir Modelos."
'                       .Panels(3).Text = "F7_Gravar": .Panels(3).ToolTipText = "Gravar/Alterar o Modelo atual."
'                       .Panels(4).Text = "F8_Novo": .Panels(4).ToolTipText = "Limpa os campos para um novo Modelo."
'                       .Panels(5).Text = "Esc_Sair": .Panels(5).ToolTipText = "Sair do Cadastro do Modelo."
'                       .Panels(6).ToolTipText = "Modelo atual. / Quantidade de Modelo."
'                  End With
'
'        S_Message "Verificando se existe arquivo..."
'                  If Not F_ResearchTables("Faturamento_ModeloNF") Then GoTo GoF_ResearchTables
'
'        S_Message "Estabelecendo Senteça de conexão..."
'                    Let SqlViewModeloNF = "Select * " & _
'                                          "From Faturamento_ModeloNF " & _
'                                          "Where ((Faturamento_ModeloNF.FlagExclusao)=False) " & _
'                                          "Order By Faturamento_ModeloNF.Descricao"
'
'        S_Message "Abrindo banco de dados..."
'                  Set rstModeloNF = CreateObject("ADODB.RecordSet")
'                  Set rstModeloNF.ActiveConnection = CnnConexao
'                  rstModeloNF.Open SqlViewModeloNF, , adOpenKeyset, adCmdTable
'
'        S_Message "Cria o cabecalho..."
'                    With ListViewModeloNF
'                           .ColumnHeaders.Clear
'                           .ListItems.Clear
'                           .ColumnHeaders.Add , , "ID", 0
'                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
'                           .ColumnHeaders.Add , , "Descrição", 1800, lvwColumnLeft
'                           .ColumnHeaders.Add , , "LP", 800, lvwColumnCenter
'                           .ColumnHeaders.Add , , "LD", 800, lvwColumnCenter
'                           .ColumnHeaders.Add , , "IN", 800, lvwColumnCenter
'                     End With
'
'        S_Message "Configuraçao local..."
'                  Let lSave = False: S_Buttom "IO", lSave, Me
'                  Let CountControl = 1
'                  S_ShotCutKey IniToShowShortcutKeyboardKeys, rstModeloNF.AbsolutePosition, rstModeloNF.RecordCount, Me
'                  Let pRecordCountActual = rstModeloNF.RecordCount
'                  SListViewModeloNF
'
'        S_Message "Posicionamento de registro..."
'                  SPosicionamento
'
'        S_EndOFMessage
'        Exit Sub
'
'GoF_ResearchTables:
'            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
'            S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'            Exit Sub
'
'errGoForm_Load:
'        S_EndOFMessage
'        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
'                 Case cErrResumeNext: Resume Next
'                 Case cErrResume: Resume
'                 Case cErrExit
'                        S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
'                        Exit Sub
'                 Case cErrEnd: End
'                 Case Else
'                        Resume Next
'        End Select
'End Sub
'
'Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'        ''on error Resume Next
'
'        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)
'
'        If IniRegisterRecordAny And lSave Then SToSave
'
'        rstModeloNF.Close
'        Set rstModeloNF = Nothing
'
'        If IniActionStartWindows Then
'           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
'        End If
'End Sub
'
'Private Sub ListViewModeloNF_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
'        S_SortKeyListView ListViewModeloNF, ColumnHeader.Index - 1
'End Sub
'
'Private Sub ListViewModeloNF_DblClick()
'        SViewModeloNF
'End Sub
'
'Private Sub ListViewModeloNF_KeyPress(KeyAscii As Integer)
'         If KeyAscii = vbKeyReturn Then SViewModeloNF
'End Sub
'
'Private Sub SSTab1_DblClick()
'
'End Sub
'
'Private Sub Text6_Change()
'
'End Sub
'
'Private Sub Text7_Change()
'
'End Sub
'
'Private Sub OptionAlinhamento_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionSecao(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionAlinhamentoCL_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionSecao(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionAlinhamentoTitulo_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionAlinhamento(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionAlinhamentoTituloCL_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionAlinhamento(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionNegrito_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            chkImprimir.SetFocus
'        End If
'End Sub
'
'Private Sub OptionNegritoCL_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            chkImprimirCL.SetFocus
'        End If
'End Sub
'
'Private Sub OptionQuebraLinha_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionNegrito(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionQuebraLinhaCL_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionNegrito(0).SetFocus
'        End If
'End Sub
'
'Private Sub OptionSecao_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionQuebraLinha(0).SetFocus
'        End If
'End Sub
'
'Private Sub Text8_Change()
'
'End Sub
'
'Private Sub Text8_KeyPress(KeyAscii As Integer)
'
'End Sub
'
'Private Sub OptionSecaoCL_KeyPress(Index As Integer, KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionQuebraLinha(0).SetFocus
'        End If
'End Sub
'
'Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
'        Select Case Button.Key
'               Case "keyExit": SToExit
'               Case "keyNew": SToNew
'               Case "keySave": SToSave
'               Case "keyExclude": SToExclude
'               Case "keySearch": SToSearch
'               Case "keyReport": SToReport
'               Case "keyLast": SToLastRegister
'               Case "keyNext": SToNextRegister
'               Case "keyPrevious": SToPreviousRegister
'               Case "keyFirst": SToFirstRegister
'        End Select
'End Sub
'
'Private Sub txtAutomatico_Change()
'        If Trim(txtAutomatico.Text) <> vbNullString Then
'           If rstModeloNF.RecordCount > 0 Then rstModeloNF.MoveFirst
'           rstModeloNF.Find "ID_Modelo=" & txtAutomatico.Text
'           If Not rstModeloNF.EOF Then SToLoad
'        End If
'
'        S_EndOFMessage
'End Sub
'
'Private Sub txtCampo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtCampo_GotFocus()
'        With txtCampo
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtCampo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtColunaCL.SetFocus
'        End If
'End Sub
'
'Private Sub txtCampo_LostFocus()
'        txtCampo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtCodigo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtCodigo_GotFocus()
'        With txtCodigo
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           If FModeloNF("Codigo") Then txtDescricao.SetFocus
'        End If
'End Sub
'
'Private Sub txtCodigo_LostFocus()
'        txtCodigo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtColuna_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtColuna_GotFocus()
'        With txtColuna
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtColuna_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtLinha.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtColuna_LostFocus()
'        txtColuna.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtColunaCL_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtColunaCL_GotFocus()
'        With txtColunaCL
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtColunaCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtLinhaCL.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtColunaCL_LostFocus()
'        txtColunaCL.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtDescricao_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtDescricao_GotFocus()
'        With txtDescricao
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtLinhaPorPaginas.SetFocus
'        End If
'End Sub
'
'Private Sub txtDescricao_LostFocus()
'        txtDescricao.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtEspacamentoDeLinha_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtEspacamentoDeLinha_GotFocus()
'        With txtEspacamentoDeLinha
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtFontesDaNota_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtFontesDaNota_GotFocus()
'        With txtFontesDaNota
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtFontesDoDetalhe_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtFontesDoDetalhe_GotFocus()
'        With txtFontesDoDetalhe
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtEspacamentoDeLinha_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           With SSTabModelosNF
'                .Tab = .Tab + 1
'                ComboCampo.SetFocus
'           End With
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtEspacamentoDeLinha_LostFocus()
'        txtEspacamentoDeLinha.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtItensDaNota_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtItensDaNota_GotFocus()
'        With txtItensDaNota
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtItensDaNota_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           ComboFontesDaNota.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtItensDaNota_LostFocus()
'        txtItensDaNota.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLargura_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLargura_GotFocus()
'        With txtLargura
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLargura_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            ComboFontes.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLargura_LostFocus()
'        txtLargura.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLarguraCL_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLarguraCL_GotFocus()
'        With txtLarguraCL
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLarguraCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            ComboFonteCL.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLarguraCL_LostFocus()
'        txtLarguraCL.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLinha_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLinha_GotFocus()
'        With txtLinha
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLinha_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtLargura.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLinha_LostFocus()
'        txtLinha.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLinhaCL_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLinhaCL_GotFocus()
'        With txtLinhaCL
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLinhaCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtLarguraCL.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLinhaCL_LostFocus()
'        txtLinhaCL.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLinhaPorPaginas_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLinhaPorPaginas_GotFocus()
'        With txtLinhaPorPaginas
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLinhaPorPaginas_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtLinhasDeDetalhes.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLinhaPorPaginas_LostFocus()
'        txtLinhaPorPaginas.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtLinhasDeDetalhes_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtLinhasDeDetalhes_GotFocus()
'        With txtLinhasDeDetalhes
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtLinhasDeDetalhes_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'           txtItensDaNota.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtLinhasDeDetalhes_LostFocus()
'        txtLinhasDeDetalhes.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtMascara_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtMascara_GotFocus()
'        With txtMascara
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtMascara_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtTitulo.SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtMascara_LostFocus()
'        txtMascara.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtMascaraCL_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtMascaraCL_GotFocus()
'        With txtMascaraCL
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtMascaraCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            txtTituloCL.SetFocus
'        End If
'End Sub
'
'Private Sub txtMascaraCL_LostFocus()
'        txtMascaraCL.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtTitulo_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtTitulo_GotFocus()
'        With txtTitulo
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtTitulo_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionAlinhamentoTitulo(0).SetFocus
'        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
'               KeyAscii = 0
'        End If
'End Sub
'
'Private Sub txtTitulo_LostFocus()
'        txtTitulo.BackColor = IniColorLostFocus
'End Sub
'
'Private Sub txtTituloCL_Change()
'        lSave = True: S_Buttom "IO", lSave, Me
'End Sub
'
'Private Sub txtTituloCL_GotFocus()
'        With txtTituloCL
'            .SelLength = .MaxLength
'            .BackColor = IniColorGoFocus
'        End With
'End Sub
'
'Private Sub txtTituloCL_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyReturn Then
'            OptionAlinhamentoTitulo(0).SetFocus
'        End If
'End Sub
'
'Private Sub txtTituloCL_LostFocus()
'        txtTituloCL.BackColor = IniColorLostFocus
'End Sub
