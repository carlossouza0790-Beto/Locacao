VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form EventosBoletos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Boletos Emitidos"
   ClientHeight    =   9495
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15435
   Icon            =   "Eventos_Boletos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9495
   ScaleWidth      =   15435
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameBoleto 
      Caption         =   "Boletos"
      Height          =   7095
      Left            =   3840
      TabIndex        =   32
      Top             =   120
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox txtTx2 
         Height          =   5895
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   35
         Top             =   360
         Width           =   5415
      End
      Begin VB.TextBox txtRetorno 
         Height          =   5895
         Left            =   6120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   34
         Top             =   360
         Width           =   5055
      End
      Begin VB.TextBox txtProtocoloRetornoImpressaoLote 
         Height          =   375
         Left            =   360
         TabIndex        =   33
         Top             =   6600
         Width           =   2295
      End
      Begin VB.Label Label8 
         Caption         =   "Protocolo de Impressão"
         Height          =   255
         Left            =   360
         TabIndex        =   36
         Top             =   6360
         Width           =   2175
      End
   End
   Begin VB.Frame FrameBoletos 
      Height          =   8175
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   15135
      Begin VB.Frame FrameBoletoAvulso 
         Caption         =   "Boleto Avulso"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000A&
         Height          =   7815
         Left            =   120
         TabIndex        =   16
         Top             =   7995
         Visible         =   0   'False
         Width           =   14895
         Begin VB.TextBox txtCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   3960
            Locked          =   -1  'True
            TabIndex        =   40
            ToolTipText     =   "Cliente "
            Top             =   600
            Width           =   6855
         End
         Begin VB.TextBox txtIDCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   3960
            MaxLength       =   150
            TabIndex        =   39
            Top             =   240
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.CommandButton cmdConsultaClientes 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   10800
            Picture         =   "Eventos_Boletos.frx":5719A
            Style           =   1  'Graphical
            TabIndex        =   38
            Top             =   600
            Width           =   375
         End
         Begin VB.TextBox txtContrato 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   3960
            MaxLength       =   20
            TabIndex        =   30
            ToolTipText     =   "Numero do Contrato"
            Top             =   3000
            Width           =   1695
         End
         Begin VB.TextBox txtObservacao 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   1020
            Left            =   3915
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   28
            ToolTipText     =   "Observação"
            Top             =   3480
            Width           =   6855
         End
         Begin VB.TextBox txtValor 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   3945
            MaxLength       =   20
            TabIndex        =   24
            ToolTipText     =   "Valor do Boleto"
            Top             =   2520
            Width           =   1695
         End
         Begin SimpleCombo.Combo ComboSubGrupo 
            Height          =   315
            Left            =   3930
            TabIndex        =   18
            ToolTipText     =   "SubGrupo Financeiro"
            Top             =   1080
            Width           =   6855
            _ExtentX        =   12091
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
         Begin SimpleCombo.Combo CmbBancos 
            Height          =   315
            Left            =   3930
            TabIndex        =   19
            ToolTipText     =   "Inform o Banco para o Financeiro"
            Top             =   1560
            Width           =   6855
            _ExtentX        =   12091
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
         Begin rdActiveDate.ActiveDate actDataVencimento 
            Height          =   315
            Left            =   3960
            TabIndex        =   22
            ToolTipText     =   "Vencimento do Boleto"
            Top             =   2040
            Width           =   1665
            _ExtentX        =   2937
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   855
            Index           =   7
            Left            =   7440
            TabIndex        =   26
            ToolTipText     =   "Sair do Boleto Avulso"
            Top             =   4800
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1508
            Caption         =   "Sair         "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_Boletos.frx":58E94
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   855
            Index           =   6
            Left            =   4200
            TabIndex        =   27
            ToolTipText     =   "Gerar NFe"
            Top             =   4800
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   1508
            Caption         =   "Gerar Boleto"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_Boletos.frx":59088
            BackColor       =   14215660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contrato:"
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
            Left            =   2880
            TabIndex        =   31
            Top             =   3000
            Width           =   960
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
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
            Index           =   17
            Left            =   2520
            TabIndex        =   29
            Top             =   3480
            Width           =   1260
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor:"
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
            Index           =   35
            Left            =   3300
            TabIndex        =   25
            Top             =   2520
            Width           =   585
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento:"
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
            Left            =   2640
            TabIndex        =   23
            Top             =   2040
            Width           =   1245
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Sub-Grupo Financeiro:"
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
            Left            =   1665
            TabIndex        =   21
            Top             =   1080
            Width           =   2220
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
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
            Index           =   0
            Left            =   3195
            TabIndex        =   20
            Top             =   1560
            Width           =   690
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente:"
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
            Left            =   3120
            TabIndex        =   17
            Top             =   600
            Width           =   765
         End
      End
      Begin VB.Frame Frame8 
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
         Height          =   2055
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   14895
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   1
            Left            =   8520
            TabIndex        =   3
            ToolTipText     =   "Pesquisar Lançamentos"
            Top             =   240
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1296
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
            Picture         =   "Eventos_Boletos.frx":59291
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   2
            Left            =   8520
            TabIndex        =   4
            ToolTipText     =   "Retirar Filtro"
            Top             =   1080
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1296
            Caption         =   "Limpar Dados"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_Boletos.frx":5949A
            BackColor       =   14215660
         End
         Begin rdActiveDate.ActiveDate ActiveDateInicial 
            Height          =   315
            Left            =   4920
            TabIndex        =   10
            Top             =   1200
            Width           =   1305
            _ExtentX        =   2302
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
         Begin rdActiveDate.ActiveDate ActiveDateFinal 
            Height          =   315
            Left            =   6240
            TabIndex        =   11
            Top             =   1200
            Width           =   1305
            _ExtentX        =   2302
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
         Begin SimpleCombo.Combo ComboBanco 
            Height          =   315
            Left            =   240
            TabIndex        =   13
            ToolTipText     =   "Informe o Banco "
            Top             =   1200
            Width           =   4215
            _ExtentX        =   7435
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
         Begin SimpleCombo.Combo ComboCliente 
            Height          =   315
            Left            =   240
            TabIndex        =   15
            ToolTipText     =   "Informe o Cliente "
            Top             =   600
            Width           =   7335
            _ExtentX        =   12938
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
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   1575
            Index           =   9
            Left            =   11400
            TabIndex        =   41
            ToolTipText     =   "Atualizar Status dos Boleto"
            Top             =   240
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   2778
            Caption         =   "Atualizar Status dos Boletos"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Eventos_Boletos.frx":59683
            BackColor       =   14215660
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Banco:"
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
            Left            =   240
            TabIndex        =   14
            Top             =   960
            Width           =   630
         End
         Begin VB.Line Line4 
            BorderStyle     =   3  'Dot
            X1              =   6720
            X2              =   7580
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Line Line2 
            BorderStyle     =   3  'Dot
            X1              =   5660
            X2              =   4920
            Y1              =   1080
            Y2              =   1080
         End
         Begin VB.Label labContasPagar 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Período de:"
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
            Left            =   5640
            TabIndex        =   12
            Top             =   960
            Width           =   1050
         End
         Begin VB.Line Line1 
            X1              =   4920
            X2              =   4920
            Y1              =   1200
            Y2              =   1080
         End
         Begin VB.Line Line3 
            X1              =   7560
            X2              =   7560
            Y1              =   1200
            Y2              =   1080
         End
         Begin VB.Label Label3 
            Caption         =   "Cliente"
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
            Height          =   255
            Left            =   240
            TabIndex        =   5
            Top             =   360
            Width           =   735
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridBoletos 
         Height          =   4695
         Left            =   120
         TabIndex        =   1
         Top             =   2280
         Width           =   14850
         _ExtentX        =   26194
         _ExtentY        =   8281
         _Version        =   393216
         ForeColorFixed  =   8388608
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
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   0
         Left            =   11520
         TabIndex        =   6
         ToolTipText     =   "Sair da Tela de Boletos"
         Top             =   7200
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1296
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
         Picture         =   "Eventos_Boletos.frx":B082D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   3
         Left            =   240
         TabIndex        =   7
         ToolTipText     =   "Reimprimir Boleto"
         Top             =   7200
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "Reimprimir Boleto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Boletos.frx":B0A21
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   4
         Left            =   4680
         TabIndex        =   8
         ToolTipText     =   "Descartar Boleto"
         Top             =   7200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Descartar Boleto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Boletos.frx":B0F10
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   6840
         TabIndex        =   9
         ToolTipText     =   "Emitir Boleto Avulso"
         Top             =   7200
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Boleto Avulso"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Boletos.frx":B110F
         BackColor       =   14215660
      End
      Begin MSComctlLib.ImageList iml 
         Left            =   14400
         Top             =   7200
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   1280
         ImageHeight     =   24
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   1
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "Eventos_Boletos.frx":1082B9
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   8
         Left            =   2400
         TabIndex        =   37
         ToolTipText     =   "Gerar PDF do Boleto"
         Top             =   7200
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   1296
         Caption         =   "PDF Boleto"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_Boletos.frx":10C435
         BackColor       =   14215660
      End
   End
End
Attribute VB_Name = "EventosBoletos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountDetalhes As Integer
Dim Celula As String
Dim Flag As Boolean
Dim Forloop As Integer
Dim NossoNumero As String
Dim IDIntegracao As String
Dim ErroBoleto As String
Dim BoletoRegistrado As String
Dim ProtocoloRetornoImpressaoLote As String
Dim ConsultarList As BoletoX.spdRetConsultarLista
Dim ConsultarItem As BoletoX.spdRetConsultarTituloItem
Dim Boletos As String
Dim i As Integer
Dim Contador As Integer

 
Private Sub StoSaveBoleto()
        On Error GoTo ErrorSaveBoleto
        CnnConexao.Execute "Insert into Vendas_Boletos (ID_Empresa, ID_Integracao, ID_Cliente, Fatura, NossoNumero, DataVencimento, Valor, Situacao, DataCadastro ) " & _
                                                        "Values " & _
                                                        "(" & EmpresaID & ", '" & IDIntegracao & "', " & txtIDCliente.Text & ", 'AVULSO', '" & NossoNumero & "', '" & actDataVencimento.Text & "' , " & Replace(Replace(txtValor.Text, ".", ""), ",", ".") & ", 'REGISTRADO', '" & Date & "')"
      
        'Inclui no Financeiro
        SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, ID_Banco, Documento, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, ID_Integracao, NossoNumero, FlagOperacao) " & _
                                       "Values " & _
                                       "(" & EmpresaID & ", '" & Date & "', " & txtIDCliente.Text & ", 9," & CmbBancos.id & ", '" & IIf(IsNull(txtContrato.Text), Null, txtContrato.Text) & "', 'AD', " & _
                                           ComboSubGrupo.id & "," & Replace(Replace(txtValor.Text, ".", ""), ",", ".") & ", '" & actDataVencimento.Text & "', '" & _
                                           actDataVencimento.Text & "', '" & txtObservacao.Text & "', '" & IDIntegracao & "', '" & NossoNumero & "', 1" & ")"
        CnnConexao.Execute SqlView
                           
        NossoNumero = NossoNumero + 1
        CnnConexao.Execute "Update Cadastro_Bancos set InicioNossoNumero = " & Str(NossoNumero) & " Where ID_Bancos = " & CmbBancos.id
        
        MsgBox "Boleto Gerado com Sucesso!", vbExclamation + vbOKOnly, "Boleto Avulso"
        
        FrameBoletoAvulso.Visible = False
        FiltrarLctos
        Exit Sub
        
ErrorSaveBoleto:
        S_ErroBox "Houve um erro ao gravar o boleto no Banco de dados. ", _
                   "Verifique os dados em tela.", _
                   "Validação de Campo..."
End Sub
Private Sub GerarBoletoAvulso()
      If txtIDCliente.Text = "" Or ComboSubGrupo.id = 0 Or CmbBancos.id = 0 Or actDataVencimento.Text = "" Or txtValor.Text = 0 Or txtContrato.Text = "" Then
                S_ErroBox "Há dados em branco para gerar o boleto. ", _
                          "Verifique os dados em tela.", _
                          "Validação de Campo..."
                Exit Sub
      End If
      If MsgBox("Confirma a Inclusão do Boleto Avulso?", _
                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
               "Pedido de Inclusão") = vbNo Then GoTo GoSToNaoIncluir
      
      CarregaConfiguracao
      DadosBoleto
      
      Dim Retorno As BoletoX.spdRetIncluirLista
      Set Retorno = FBoletoX.Incluir(txtTx2.Text)
      Dim listaIdsIntegracao As String
      Dim strRetorno As String
      Dim Situacao As String
      Dim i As Integer
    
      txtRetorno.Text = ".:: INCLUIR BOLETO ::."
      txtRetorno.Text = txtRetorno.Text & vbNewLine & "Mensagem : " & Retorno.Mensagem
      txtRetorno.Text = txtRetorno.Text & vbNewLine & "Status : " & Retorno.status
      txtRetorno.Text = txtRetorno.Text & vbNewLine
    
      For i = 0 To Retorno.Count - 1
        txtRetorno.Text = txtRetorno.Text & "Item : " & CStr(i + 1) & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Número Documento : " & Retorno.Item(i).NumeroDocumento & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Id Integração : " & Retorno.Item(i).IDIntegracao & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Situação : " & Retorno.Item(i).Situacao & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Nosso Número : " & Retorno.Item(i).NossoNumero & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Banco : " & Retorno.Item(i).Banco & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Conta : " & Retorno.Item(i).conta & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Convênio : " & Retorno.Item(i).Convenio & vbNewLine
        txtRetorno.Text = txtRetorno.Text & "Erro : " & Retorno.Item(i).Erro & vbNewLine
        ErroBoleto = Retorno.Item(i).Erro
        Situacao = Retorno.Item(i).Situacao
        If i = 0 Then
           listaIdsIntegracao = Retorno.Item(i).IDIntegracao
        Else
           listaIdsIntegracao = listaIdsIntegracao & "," & Retorno.Item(i).IDIntegracao
        End If
    
        IDIntegracao = listaIdsIntegracao
    
      Next i
      'Sleep 3000
      If Situacao = "FALHA" Or Situacao = "" Or IDIntegracao = "" Then
            S_ErroBox "A Situação do boleto com Falha. ", _
                      "A operação não irá continuar. Motivo " & ErroBoleto, _
                      "Validação de Campos"
            Exit Sub
      Else
            FVerificaSitucaoBoleto (Situacao)
      End If
      
GoSToNaoIncluir:
End Sub

Private Function FVerificaSitucaoBoleto(Situacao As String)

        Select Case Situacao
               Case "SALVO"
                    FSalvo (IDIntegracao)
               Case "REGISTRADO"
                    FRegistrado (IDIntegracao)
                    Exit Function
               Case "FALHA"
                    If Not FFalha(IDIntegracao) Then Exit Function
               Case "EMITIDO"
                    FEmitido (IDIntegracao)
                    Exit Function
               Case "REJEITADO"
                   If Not FFalha(IDIntegracao) Then Exit Function
               Case "LIQUIDADO"
                   If Not FLiquidado(IDIntegracao) Then Exit Function
               Case "BAIXADO"
                   If Not FBaixado(IDIntegracao) Then Exit Function
               Case "PENDENTE_RETENTATIVA"
                   If Not FRetentativa(IDIntegracao) Then Exit Function
         End Select
         'S_ErroBox "A Situação do boleto informado é " & Situacao, _
         '          "Tecle algo para continuar.", _
         '          "Validação de Boletos"
        
         
End Function

Private Function FSalvo(IDIntegracao As String)
        Dim BoletoSalvo As String
        BoletoSalvo = FConsultarBoleto(IDIntegracao)
        FVerificaSitucaoBoleto BoletoSalvo
End Function
Private Function FFalha(IDIntegracao As String) As Boolean
        Dim BoletoSalvo As String
        BoletoSalvo = FConsultarBoleto(IDIntegracao)
        If ErroBoleto <> "" Then
             S_ErroBox "Boleto com Falha ou Rejeitado: " & ErroBoleto, _
                       "Boleto será descartado", _
                       "Validação de Campos"
             DescartarBoletos (IDIntegracao)
             FFalha = False
        End If
        FFalha = True
End Function
Private Function FEmitido(IDIntegracao As String) As Boolean
        GerarProtocoloImpressao
        If txtProtocoloRetornoImpressaoLote.Text <> "" Then ImprimirLote
        FEmitido = True
End Function
Private Function FRegistrado(IDIntegracao As String) As Boolean
        'Dim BoletoRegistrado As String
        If ErroBoleto = "" Or ErroBoleto = "REGISTRADO, " Then
             BoletoRegistrado = FConsultarBoleto(IDIntegracao)
             If BoletoRegistrado = "REGISTRADO" Then
                GerarProtocoloImpressao
                If ProtocoloRetornoImpressaoLote <> "" Then ImprimirLote
                StoSaveBoleto
                FRegistrado = True
             End If
        Else
            S_ErroBox "Mensagem: " & ErroBoleto, _
                      "Atualize o campo Inicio Nosso Numero no cadastro do Banco.", _
                      "Validação de Campos"
             FRegistrado = False
             DescartarBoletos (IDIntegracao)
       End If
End Function
Private Function FLiquidado(IDIntegracao As String) As Boolean
            S_ErroBox "Boleto Liquidado: " & ErroBoleto, _
                      "Esse  boleto consta como liquidado no Banco de dados.", _
                      "Validação de Campos"
            FLiquidado = False
End Function
Private Function FBaixado(IDIntegracao As String) As Boolean
            S_ErroBox "Boleto Baixado: " & ErroBoleto, _
                      "Esse  boleto consta como Baixado no Banco de dados.", _
                      "Validação de Campos"
            FBaixado = False
End Function
Private Function FRetentativa(IDIntegracao As String)
      'verificar com o suporte
            S_ErroBox "Boleto com Falha na Inclusão: " & ErroBoleto, _
                      "Esse  boleto não foi Registrado.", _
                      "Validação de Campos"
            FRetentativa = False
End Function

Private Sub DadosBoleto()
        Dim rstDadosBoleto As New ADODB.Recordset
        Dim cmdDadosBoleto As New ADODB.Command
        Dim axCep, AxCelular, AxTelefone As String
        
        Dim rstClientes As New ADODB.Recordset
        Dim rstBancos As New ADODB.Recordset
        SqlView = "Select * from Cadastro_Clientes where Id_Cliente = " & txtIDCliente.Text
        Set rstClientes = CreateObject("ADODB.Recordset")
        Set rstClientes.ActiveConnection = CnnConexao
             rstClientes.Open SqlView, , adOpenForwardOnly, adLockReadOnly
        If rstClientes.EOF() Then
                S_ErroBox "Cliente não encontrado para gerar os boletos", _
                          "Informe Cliente para gerar os boletos", _
                          "Validações de Campos"

        End If
        SqlView = "Select * from Cadastro_Bancos where ID_Bancos = " & CmbBancos.id
        Set rstBancos = CreateObject("ADODB.Recordset")
        Set rstBancos.ActiveConnection = CnnConexao
             rstBancos.Open SqlView, , adOpenForwardOnly, adLockReadOnly
        If rstBancos.EOF() Then
                S_ErroBox "Banco não encontrado para gerar os boletos", _
                          "Informe o Banco para gerar os boletos", _
                          "Validações de Campos"

        End If
        With rstBancos
             If .RecordCount > 0 Then
                     If IsNull(!SequenciaArquivoRemessa) Or IsNull(!ContaCorrente) Or IsNull(!Digito) Or IsNull(!numero) Or IsNull(!Nome) Or IsNull(rstClientes!CNPJ) Or IsNull(!InicioNossoNumero) Then
                          S_ErroBox "Faltam Informações Importantes para Gerar o boleto. ", _
                                    "Verifique o Dados no Cadastro de Bancos, como Conta Corrente, Digito, Convênio.", _
                                    "Validação de Campos"
                          Exit Sub
                     End If
                     If Not IsNull(rstClientes!cep) Then axCep = F_OnlyNumbers(rstClientes!cep)
                     If Not IsNull(rstClientes!Celular) Then AxCelular = F_OnlyNumbers(rstClientes!Celular)
                     If Not IsNull(rstClientes!Telefone) Then AxTelefone = F_OnlyNumbers(rstClientes!Telefone)
                     
                     
                     txtTx2.Text = "INCLUIRBOLETO" & vbNewLine
                     txtTx2.Text = txtTx2.Text & "CedenteContaNumero=" & F_OnlyNumbers(!ContaCorrente) & vbNewLine
                     txtTx2.Text = txtTx2.Text & "CedenteContaNumeroDV=" & F_OnlyNumbers(!Digito) & vbNewLine
                     txtTx2.Text = txtTx2.Text & "CedenteConvenioNumero=" & !SequenciaArquivoRemessa & vbNewLine
                     txtTx2.Text = txtTx2.Text & "CedenteContaCodigoBanco=" & !numero & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloDocEspecie=01" & vbNewLine
                     
                     txtTx2.Text = txtTx2.Text & "SacadoEmail=" & rstClientes!email & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoNome=" & rstClientes!Nome & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoCPFCNPJ=" & F_OnlyNumbers(rstClientes!CNPJ) & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoCEP=" & axCep & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoCelular=" & Left(AxCelular, 20) & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoNumero=" & rstClientes!numero & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoBairro=" & rstClientes!Bairro & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoCidade=" & rstClientes!Cidade & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoLogradouro=" & rstClientes!Endereco & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoPais=BRASIL" & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoEnderecoUF=" & rstClientes!Estado & vbNewLine
                     txtTx2.Text = txtTx2.Text & "SacadoTelefone=" & Left(AxTelefone, 20) & vbNewLine
                     
                     txtTx2.Text = txtTx2.Text & "TituloNossoNumero=" & !InicioNossoNumero & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloNumeroDocumento=5" & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloDataVencimento=" & actDataVencimento.Text & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloDataEmissao= " & Date & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloVariacaoCarteira=" & !Carteira & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloValor= " & Replace(txtValor, ".", "") & vbNewLine
                     
                     txtTx2.Text = txtTx2.Text & "TituloMensagem01=" & !InformacaoCaixa1 & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloMensagem02=" & !InformacaoCaixa2 & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloMensagem03=" & !InformacaoCaixa3 & vbNewLine
                     
                     txtTx2.Text = txtTx2.Text & "TituloInformacoesAdicionais= " & txtObservacao.Text & " CONTRATO " & txtContrato & vbNewLine
                     txtTx2.Text = txtTx2.Text & "TituloInstrucoes=" & vbNewLine
                     
                     txtTx2.Text = txtTx2.Text & "SALVARBOLETO" & vbNewLine
                     NossoNumero = !InicioNossoNumero
                    
            End If
       End With
 
End Sub

Private Sub DescartarBoletos(IDIntegracao As String)

    Dim DescarteList As BoletoX.spdRetDescartarLista
    Dim DescarteItem As BoletoX.spdRetDescartarTituloItem
    
    Set DescarteList = FBoletoX.Descartar(IDIntegracao)
    
    txtRetorno.Text = ""
    If (DescarteList.status = "ERRO") Then
         txtRetorno.Text = txtRetorno.Text & "ErroClasse: " & DescarteList.ErroClasse
    End If
  
    Set DescarteItem = DescarteList.Item(0)
    txtRetorno.Text = txtRetorno.Text & "Item: 1" & vbNewLine
    txtRetorno.Text = txtRetorno.Text & "IdIntegracao: " & DescarteItem.IDIntegracao & vbNewLine
    txtRetorno.Text = txtRetorno.Text & "Erro: " & DescarteItem.Erro & vbNewLine
    txtRetorno.Text = txtRetorno.Text & "ErroClasse: " & DescarteItem.ErroClasse & vbNewLine
  
End Sub

Private Sub SCombos()

     S_Message "Carregando Clientes..."
               Dim rstCombos As New ADODB.Recordset
               Dim cmdCombos As New ADODB.Command

               Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Clientes"
               Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboCliente.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With

      S_Message "Carregando Bancos..."
               Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Bancos"
               Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       ComboBanco.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With
                 
                  Set cmdCombos.ActiveConnection = CnnConexao
                   cmdCombos.CommandText = "Pesquisa_Bancos"
               Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
               With rstCombos
                    If .RecordCount > 0 Then
                       .MoveLast: .MoveFirst
                       CmbBancos.DataArray = .GetRows(.RecordCount)
                    End If
                    .Close
                    Set rstCombos = Nothing
                    Set cmdCombos = Nothing
                 End With
     S_Message "Carregando SubGrupo"
                  Set cmdCombos.ActiveConnection = CnnConexao
                      cmdCombos.CommandText = "SPReturn_TabelaSubGrupo"
                  Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboSubGrupo.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                       Set cmdCombos = Nothing
                  End With

        S_EndOFMessage
End Sub


Private Function FConsisteBoleto(aField As String) As Boolean
        Let Flag = True
        Select Case aField
               Case "Banco"
                    If Trim(ComboBanco.id) = 0 Then
                          S_ErroBox "Banco não informado para gerar os boletos", _
                                    "Informe um banco para gerar os boletos", _
                                    "Validações de Campos"
                          Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case aField
                  Case "Banco": ComboBanco.SetFocus
           End Select
        End If
        FConsisteBoleto = Flag
End Function

Private Sub FiltrarLctos()
   On Error GoTo ErroFiltrarLctos
                        Dim Consulta As String
                        Dim Parametro As String
                        Dim intX As Integer
                        Dim rstPesquisarEventos As New ADODB.Recordset
                        Dim cmdPesquisarEventos As New ADODB.Command

                        If ComboCliente.id = 0 And ComboBanco.id = 0 Then
                              Consulta = "SP_ReturnBoletosEmitidos"
                              Parametro = ActiveDateInicial.Text & "," & ActiveDateFinal.Text
                        End If

                        If ComboCliente.id > 0 Then
                             Consulta = "SP_ReturnBoletosPorCliente"
                        End If
                        If ComboBanco.id > 0 Then
                             Consulta = "SP_ReturnBoletosPorBanco"
                        End If

                        'If Parametro = "" Then
                        '   MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                        '   Exit Sub
                        'End If

                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = Consulta
                        If ComboCliente.id = 0 And ComboBanco.id = 0 Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text), adCmdStoredProc)
                        End If
                        If ComboCliente.id > 0 Then
                            Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text, ComboCliente.id), adCmdStoredProc)
                        End If
                        If ComboBanco.id > 0 Then
                            Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(ActiveDateInicial.Text, ActiveDateFinal.Text, ComboBanco.id), adCmdStoredProc)
                        End If
                        With rstPesquisarEventos
                             STitle
                             If .RecordCount > 0 Then
                                Do While Not .EOF
                                         If Not IsNull(!ID_Boleto) Then
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 0) = !ID_Boleto
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 1) = !DataCadastro
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 3) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 4) = IIf(IsNull(!NumeroFatura), "AVULSO", !NumeroFatura)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 5) = IIf(IsNull(!NossoNumero), vbNullString, !NossoNumero)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 6) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 7) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 8) = IIf(IsNull(!DataRecebimento), vbNullString, !DataRecebimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 9) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 10) = IIf(IsNull(!ID_Integracao), vbNullString, !ID_Integracao)
                                                S_FlexGridColor MSHFlexGridBoletos
                                                If !Situacao = "LIQUIDADO" Then
                                                        If (MSHFlexGridBoletos.Rows - 1) >= 1 Then 'for Even number Rows
                                                             For intX = 0 To MSHFlexGridBoletos.Cols - 1
                                                                    MSHFlexGridBoletos.Row = MSHFlexGridBoletos.Rows - 1
                                                                    MSHFlexGridBoletos.Col = intX
                                                                    MSHFlexGridBoletos.CellBackColor = RGB(123, 104, 238)
                                                             Next intX
                                                        End If
                                                End If
                                                If !Situacao = "BAIXADO" Then
                                                        If (MSHFlexGridBoletos.Rows - 1) >= 1 Then 'for Even number Rows
                                                             For intX = 0 To MSHFlexGridBoletos.Cols - 1
                                                                    MSHFlexGridBoletos.Row = MSHFlexGridBoletos.Rows - 1
                                                                    MSHFlexGridBoletos.Col = intX
                                                                    MSHFlexGridBoletos.CellBackColor = RGB(255, 0, 0)
                                                             Next intX
                                                        End If
                                                End If
                                                MSHFlexGridBoletos.AddItem vbNullString
                                         End If
                                         .MoveNext
                                Loop
                             End If
                        End With
                       
                        Exit Sub
                        
ErroFiltrarLctos:
            S_ErroBox "Problemas ao carregar as informações dos Boletos", _
                      "Entre em contato com o Suporte", _
                      "Validações de Campos"
End Sub
Private Sub DesfazerFiltro()
        STitle
        ComboCliente.SetFocus
End Sub

Private Sub STitle()
        S_Message "Montando Grid de Eventos..."
        With MSHFlexGridBoletos
             .Clear: .Rows = 2: .Cols = 11: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0
             .Col = 1: .Text = "Data": .ColWidth(1) = 1100: .ColAlignment(1) = flexAlignCenterCenter  ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 2: .Text = "Cliente": .ColWidth(2) = 3500: .ColAlignment(2) = flexAlignLeftCenter ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 3: .Text = "Obra": .ColWidth(3) = 3280: .ColAlignment(3) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 4: .Text = "Fatura": .ColWidth(4) = 900: .ColAlignment(4) = flexAlignLeftCenter   ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 5: .Text = "Nosso Numero": .ColWidth(5) = 1400: .ColAlignment(5) = flexAlignLeftCenter  ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 6: .Text = "Valor": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignRightCenter   ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 7: .Text = "Vcto.": .ColWidth(7) = 1100: .ColAlignment(7) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 8: .Text = "Recebimento": .ColWidth(8) = 1200: .ColAlignment(8) = flexAlignLeftCenter    ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 9: .Text = "Status": .ColWidth(9) = 1250: .ColAlignment(9) = flexAlignCenterCenter ': Set .CellPicture = iml.ListImages(1).Picture
             .Col = 10: .Text = "Status": .ColWidth(10) = 0
        End With
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
End Function

Private Sub actDataVencimento_GotFocus()
        With actDataVencimento
               .SelLength = Len(.Text)
               .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataVencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValor.SetFocus
End Sub

Private Sub actDataVencimento_LostFocus()
        actDataVencimento.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateFinal_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub ActiveDateFinal_LostFocus()
        ActiveDateFinal.BackColor = IniColorLostFocus
End Sub

Private Sub ActiveDateInicial_GotFocus()
        With ActiveDateInicial
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActiveDateInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActiveDateFinal.SetFocus
End Sub

Private Sub ActiveDateInicial_LostFocus()
        ActiveDateInicial.BackColor = IniColorLostFocus
End Sub

Private Sub CmbBancos_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then actDataVencimento.SetFocus
End Sub

Private Sub cmbCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboSubGrupo.SetFocus
End Sub

Private Sub cmdConsultaClientes_Click()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Cliente"
                .Show
        End With
End Sub

Private Sub ComboBanco_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then ActiveDateInicial.SetFocus
End Sub

Private Sub ComboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboBanco.SetFocus
End Sub

Private Sub ComboSubGrupo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CmbBancos.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Me.Top = 60
        Show
        CarregaConfiguracao
        SCombos
        STitle
        If NomeUsuario = "HIBRIDUS" Then FrameBoleto.Visible = True
        ActiveDateInicial.Text = CDate(Date - 30)  '  "01/01/" & Year(Date)
        ActiveDateFinal.Text = Date
        ComboCliente.SetFocus
        
errGoForm_Load:
    S_EndOFMessage
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)

        Select Case Index
               Case 0: SToExit
               Case 1: FiltrarLctos
               Case 2: DesfazerFiltro
               Case 3: FReimprimirBoleto
               Case 4: DescartarBoletoGerado
               Case 5: FrameBoletoAvulso.Visible = True: FrameBoletoAvulso.Top = 240: txtCliente.SetFocus
               Case 6: GerarBoletoAvulso
               Case 7: FrameBoletoAvulso.Visible = False
               Case 8: FGerarPDFBoleto
               Case 9: SVerificaStatusBoletos
        End Select
End Sub

'Verifica os Status dos Boletos emitidos
Private Sub SVerificaStatusBoletos()
        On Error GoTo SErrorStatusBoletos

            S_Message "Atualizando Status dos Boletos..."
            MSGAlerta.titulo = "Boletos"
            MSGAlerta.Mensagem = "Atualizando Status dos Boletos.... Aguarde!"
            MSGAlerta.Show
            DoEvents
            CarregaConfiguracao
            STitle
            Dim rstPesquisarEventos As New ADODB.Recordset
            Dim cmdPesquisarEventos As New ADODB.Command
            Boletos = ""
            Contador = 0
            Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                cmdPesquisarEventos.CommandText = "SP_ReturnBoletosNaoBaixados"
            Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, , adCmdStoredProc)
            With rstPesquisarEventos
                    If .RecordCount > 0 Then
                       Do While Not .EOF
                               If Not IsNull(!ID_Integracao) And Len(!ID_Integracao) > 0 Then
                                   Boletos = Boletos & !ID_Integracao & ","
                                   BaixarBoleto !ID_Integracao
                               End If
                               .MoveNext
                       Loop
                       'Boletos = Left(Boletos, Len(Boletos) - 1)
                       'If Boletos <> "" Then BaixarBoleto (Boletos)
                    End If
            End With
            Unload MSGAlerta
SErrorStatusBoletos:
       S_EndOFMessage
End Sub

Private Sub BaixarBoleto(Boleto As String)

 Set ConsultarList = FBoletoX.Consultar(Boleto)

 If ConsultarList.status = "FALHA" Then Exit Sub
 For i = 0 To ConsultarList.Count - 1
         Set ConsultarItem = ConsultarList.Item(i)
         If ConsultarItem.Situacao = "LIQUIDADO" Then
               Contador = Contador + 1
                 'atualizando o Boleto
                SqlView = ""
                SqlView = SqlView & " Update Vendas_Boletos set "
                SqlView = SqlView & " ValorRecebido = " & Replace(Replace(ConsultarItem.PagamentoValorPago, ".", ""), ",", ".")
                If ConsultarItem.PagamentoData <> "" Then SqlView = SqlView & ",DataRecebimento = '" & CDate(ConsultarItem.PagamentoData) & "'"
                SqlView = SqlView & ",Situacao = '" & ConsultarItem.Situacao & "'"
                SqlView = SqlView & " Where ID_Integracao = '" & ConsultarItem.IDIntegracao & "'"
                CnnConexao.Execute SqlView
                'atualizando o Financeiro
                SqlView = "Update Financeiro_Financas set " & _
                          " ValorPago = " & Replace(Replace(ConsultarItem.PagamentoValorPago, ".", ""), ",", ".") & "," & _
                          " DataPagamento = '" & CDate(ConsultarItem.PagamentoData) & "'," & _
                          " FlagStatus = 1 " & _
                          " Where ID_Integracao = '" & ConsultarItem.IDIntegracao & "'"
                CnnConexao.Execute SqlView
                
                Dim rstPesquisarEventos As New ADODB.Recordset
                Dim cmdPesquisarEventos As New ADODB.Command

                Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                    cmdPesquisarEventos.CommandText = "SP_ReturnBoletosBaixados"
                Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, ConsultarItem.IDIntegracao, adCmdStoredProc)
                
                With rstPesquisarEventos
                If .RecordCount > 0 Then
                                Do While Not .EOF
                                         If Not IsNull(!ID_Boleto) Then
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 0) = !ID_Boleto
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 1) = !DataCadastro
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 2) = IIf(IsNull(!Nome), vbNullString, !Nome)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 3) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 4) = IIf(IsNull(!NumeroFatura), "AVULSO", !NumeroFatura)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 5) = IIf(IsNull(!NossoNumero), vbNullString, !NossoNumero)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 6) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 7) = IIf(IsNull(!DataVencimento), vbNullString, !DataVencimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 8) = IIf(IsNull(!DataRecebimento), vbNullString, !DataRecebimento)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 9) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                MSHFlexGridBoletos.TextMatrix(MSHFlexGridBoletos.Rows - 1, 10) = IIf(IsNull(!ID_Integracao), vbNullString, !ID_Integracao)
                                                S_FlexGridColor MSHFlexGridBoletos
                                                MSHFlexGridBoletos.AddItem vbNullString
                                         End If
                                         .MoveNext
                                Loop
                      End If
             End With
         End If
  Next i
  
  
End Sub
Private Sub FGerarPDFBoleto()
      Dim BoletoRegistrado As String
        Dim SalvarPDFLote As spdRetSalvarLoteImpressaoPDF
        Dim Celula As String
        Dim CountDetalhes As Integer
        With MSHFlexGridBoletos
            For CountDetalhes = 1 To .Rows - 1
                .Col = 1
                Celula = .TextMatrix(CountDetalhes, 1)
                .Row = CountDetalhes
                If Trim(.TextMatrix(CountDetalhes, 10)) <> vbNullString And .CellBackColor = vbGreen Then
                        IDIntegracao = .TextMatrix(CountDetalhes, 10)
                        NossoNumero = .TextMatrix(CountDetalhes, 5)
                        BoletoRegistrado = FConsultarBoleto(IDIntegracao)
                        If BoletoRegistrado = "REGISTRADO" Then
                           GerarProtocoloImpressao
                           If ProtocoloRetornoImpressaoLote <> "" Then
                               'SalvarBoletoPDF ProtocoloRetornoImpressaoLote
                                Set SalvarPDFLote = FBoletoX.SalvarLoteImpressaoPDF(ProtocoloRetornoImpressaoLote, "C:\Temp\Boleto-" & NossoNumero & ".pdf")
                           End If
                                
                               
                        Else
                                 S_ErroBox "Status do Boleto " & .TextMatrix(CountDetalhes, 5), _
                                           "Esse  boleto consta como " & BoletoRegistrado, _
                                           "Validação de Campos"
                        End If
                End If
            Next
        End With
        
End Sub


Private Sub MSHFlexGridBoletos_Click()
        Dim Forloop As Integer
        With MSHFlexGridBoletos
               For Forloop = 0 To .Cols - 1
                    .Col = Forloop
                    .CellBackColor = IIf(.CellBackColor = vbGreen, vbWhite, vbGreen) 'Muda a Cor do Fundo
                    .CellForeColor = vbBlack 'Muda a Cor da Letra
               Next
        End With
End Sub
Private Function FConsultarBoleto(Boleto) As String
 On Error GoTo ErroConsultarBoleto
            Dim ConsultarList As BoletoX.spdRetConsultarLista
            Dim ConsultarItem As BoletoX.spdRetConsultarTituloItem
            Dim i As Integer
            Dim j As Integer
            Set ConsultarList = FBoletoX.Consultar(Boleto)
            Set ConsultarItem = ConsultarList.Item(0)
            NossoNumero = ConsultarItem.TituloNossoNumero
            FConsultarBoleto = ConsultarItem.Situacao
ErroConsultarBoleto:

End Function


Private Function FReimprimirBoleto()
        Dim BoletoRegistrado As String
        
        Dim Celula As String
        Dim CountDetalhes As Integer
        With MSHFlexGridBoletos
            For CountDetalhes = 1 To .Rows - 1
                .Col = 1
                Celula = .TextMatrix(CountDetalhes, 1)
                .Row = CountDetalhes
                If Trim(.TextMatrix(CountDetalhes, 10)) <> vbNullString And .CellBackColor = vbGreen Then
                        IDIntegracao = .TextMatrix(CountDetalhes, 10)
                        NossoNumero = .TextMatrix(CountDetalhes, 5)
                        BoletoRegistrado = FConsultarBoleto(IDIntegracao)
                        If BoletoRegistrado = "REGISTRADO" Then
                           GerarProtocoloImpressao
                           If ProtocoloRetornoImpressaoLote <> "" Then ImprimirLote
                        Else
                                 S_ErroBox "Status do Boleto " & .TextMatrix(CountDetalhes, 5), _
                                           "Esse  boleto consta como " & BoletoRegistrado, _
                                           "Validação de Campos"
                        End If
                End If
            Next
        End With
        
End Function


Private Sub GerarProtocoloImpressao()
        Dim ImprimirLoteList As spdRetImprimirLote
        Dim TipoImpressao As String
        TipoImpressao = "0"
        Set ImprimirLoteList = FBoletoX.ImprimirLote(IDIntegracao, TipoImpressao)
      
        If (ImprimirLoteList.Protocolo <> "") And (ImprimirLoteList.status <> "ERRO") Then
           ProtocoloRetornoImpressaoLote = ImprimirLoteList.Protocolo
        Else
           ProtocoloRetornoImpressaoLote = ""
        End If
     
End Sub
Private Sub ImprimirLote()
        Dim Impressao As spdRetConsultarLoteImpressao
        Set Impressao = FBoletoX.ConsultarLoteImpressao(ProtocoloRetornoImpressaoLote, "")
        If (Impressao.status = "ERRO") Then
             S_ErroBox "Impressão do Boleto " & NossoNumero, _
                       "Ocorreu um erro na Impressão " & Impressao.ErroClasse, _
                       "Validação de Campos"
        End If
End Sub

Private Sub DescartarBoletoGerado()

  Dim GerarResposta As BoletoX.spdRetGerarRemessaBaixa

'  Set GerarResposta = FBoletoX.GerarRemessaBaixa(txtIdIntegracao.Text)
'  If (GerarResposta.Protocolo <> "") Then
'      SqlView = GerarResposta.Protocolo
'  End If
'  txtRetorno.Text = ".:: Gerar Baixa::."
'  txtRetorno.Text = txtRetorno.Text & vbNewLine & "Mensagem : " & GerarResposta.Mensagem
'  txtRetorno.Text = txtRetorno.Text & vbNewLine & "Status : " & GerarResposta.status
'  txtRetorno.Text = txtRetorno.Text & vbNewLine & "Protocolo: " & GerarResposta.Protocolo
'
  With MSHFlexGridBoletos
            For CountDetalhes = 1 To .Rows - 1
                .Col = 1
                Celula = .TextMatrix(CountDetalhes, 1)
                .Row = CountDetalhes
                If Trim(.TextMatrix(CountDetalhes, 9)) <> vbNullString And .CellBackColor = vbGreen Then
                        IDIntegracao = .TextMatrix(CountDetalhes, 10)
                        NossoNumero = .TextMatrix(CountDetalhes, 5)
                        If MsgBox("Deseja Realmente dar Baixa no Boleto " & NossoNumero & "?", vbInformation + vbYesNo, "Pedido de Baixa do Boleto") = vbNo Then GoTo GoNaoBaixar
                        
                        Set GerarResposta = FBoletoX.GerarRemessaBaixa(IDIntegracao)
                        If (GerarResposta.status = "ERRO") Then
                           S_ErroBox "Erro ao Descartar o Boleto " & .TextMatrix(CountDetalhes, 5), _
                                     "Motivo: " & GerarResposta.ErroClasse, _
                                     "Validação de Campos"
                        Else
                            S_ErroBox "Boleto " & NossoNumero & " Baixado com Sucesso ", _
                                      "Sucesso ", _
                                      "Validação de Campos"
                            CnnConexao.Execute " Update Vendas_Boletos set Situacao = 'BAIXADO'" & _
                                               " Where ID_Integracao = '" & IDIntegracao & "'"
                            FiltrarLctos
                        End If
                End If
            Next
        End With
        
GoNaoBaixar:
End Sub


Private Sub txtContrato_GotFocus()
         With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtContrato_LostFocus()
        txtContrato.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
         With txtObservacao
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(6).SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
         txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtValor_GotFocus()
         With txtValor
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             txtContrato.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
          End If
End Sub

Private Sub txtValor_LostFocus()
         If txtValor.Text = vbNullString Then txtValor.Text = "0,00"
         txtValor.Text = Format(txtValor.Text, cMaskCurrency)
         txtValor.BackColor = IniColorLostFocus
End Sub
