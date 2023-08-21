VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FaturamentoFaturarCalculos 
   BorderStyle     =   0  'None
   Caption         =   "Faturamento"
   ClientHeight    =   6420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10725
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10725
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameFaturamento 
      Height          =   6375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   10575
      Begin mccommandv102.mcroundbutton mcroundbuttonFaturar 
         Height          =   495
         Index           =   0
         Left            =   7080
         TabIndex        =   87
         Top             =   3960
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         Caption         =   "Gerar Nota Fiscal >>"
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
      Begin VB.Frame Frame2 
         Caption         =   "Tipo de Documento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   77
         Top             =   4560
         Width           =   6135
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   3
            Left            =   5640
            Picture         =   "Faturamento_FaturarCalculos.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   86
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   1
            Left            =   5640
            Picture         =   "Faturamento_FaturarCalculos.frx":1CFA
            Style           =   1  'Graphical
            TabIndex        =   85
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   0
            Left            =   5640
            Picture         =   "Faturamento_FaturarCalculos.frx":39F4
            Style           =   1  'Graphical
            TabIndex        =   78
            Top             =   360
            Width           =   375
         End
         Begin SimpleCombo.Combo ComboCondicoesPagamento 
            Height          =   315
            Left            =   2160
            TabIndex        =   79
            Top             =   1080
            Width           =   3495
            _ExtentX        =   6165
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
         Begin SimpleCombo.Combo ComboPortador 
            Height          =   315
            Left            =   2160
            TabIndex        =   80
            Top             =   720
            Width           =   3495
            _ExtentX        =   6165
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
         Begin SimpleCombo.Combo ComboDocumento 
            Height          =   315
            Left            =   2160
            TabIndex        =   81
            Top             =   360
            Width           =   3495
            _ExtentX        =   6165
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
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            Caption         =   "Condições de Pagamento"
            Height          =   195
            Index           =   43
            Left            =   240
            TabIndex        =   84
            Top             =   1080
            Width           =   1830
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            Caption         =   "Portador:"
            Height          =   195
            Index           =   42
            Left            =   1425
            TabIndex        =   83
            Top             =   720
            Width           =   645
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            Caption         =   "Documento"
            Height          =   195
            Index           =   41
            Left            =   1245
            TabIndex        =   82
            Top             =   360
            Width           =   825
         End
      End
      Begin VB.Frame FrameFaturamento 
         Caption         =   "Duplicatas / Boleto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Index           =   1
         Left            =   6240
         TabIndex        =   74
         Top             =   4560
         Width           =   4215
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridDuplicatas 
            Height          =   1215
            Left            =   120
            TabIndex        =   75
            Top             =   360
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   2143
            _Version        =   393216
            FixedCols       =   0
            BackColorBkg    =   -2147483643
            _NumberOfBands  =   1
            _Band(0).Cols   =   2
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Transportadora:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2175
         Left            =   120
         TabIndex        =   47
         Top             =   2280
         Width           =   6855
         Begin VB.CommandButton CommandButtonTable 
            Appearance      =   0  'Flat
            Height          =   300
            Index           =   2
            Left            =   1800
            Picture         =   "Faturamento_FaturarCalculos.frx":56EE
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   1680
            Width           =   375
         End
         Begin MSMask.MaskEdBox MaskPlaca 
            Height          =   315
            Left            =   120
            TabIndex        =   73
            Top             =   1680
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin rdActiveDate.ActiveDate activedateData 
            Height          =   315
            Left            =   2160
            TabIndex        =   72
            Top             =   1680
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
         Begin SimpleCombo.Combo ComboUF 
            Height          =   315
            Left            =   1200
            TabIndex        =   71
            Top             =   1680
            Width           =   615
            _ExtentX        =   1085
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
         Begin SimpleCombo.Combo ComboTipoFrete 
            Height          =   315
            Left            =   5040
            TabIndex        =   67
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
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
         Begin SimpleCombo.Combo ComboViaDeTransporte 
            Height          =   315
            Left            =   3360
            TabIndex        =   66
            Top             =   480
            Width           =   1695
            _ExtentX        =   2990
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
         Begin SimpleCombo.Combo ComboTransportadora 
            Height          =   315
            Left            =   120
            TabIndex        =   65
            Top             =   480
            Width           =   3255
            _ExtentX        =   5741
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
         Begin VB.TextBox txtPesoLiquido 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4440
            TabIndex        =   54
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtHora 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3480
            TabIndex        =   53
            Top             =   1680
            Width           =   1095
         End
         Begin VB.TextBox txtEspecie 
            Height          =   315
            Left            =   120
            TabIndex        =   52
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   2280
            TabIndex        =   51
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtMarca 
            Height          =   315
            Left            =   1200
            TabIndex        =   50
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtPesoEmbalagem 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5520
            TabIndex        =   49
            Top             =   1080
            Width           =   1215
         End
         Begin VB.TextBox txtVolume 
            Height          =   315
            Left            =   3360
            TabIndex        =   48
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data:"
            Height          =   195
            Index           =   35
            Left            =   2160
            TabIndex        =   70
            Top             =   1440
            Width           =   390
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Hora:"
            Height          =   195
            Index           =   34
            Left            =   3480
            TabIndex        =   69
            Top             =   1440
            Width           =   390
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "UF"
            Height          =   195
            Index           =   33
            Left            =   1320
            TabIndex        =   68
            Top             =   1440
            Width           =   210
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Transportadora:"
            Height          =   195
            Index           =   32
            Left            =   120
            TabIndex        =   64
            Top             =   240
            Width           =   1125
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Via de Transporte:"
            Height          =   195
            Index           =   31
            Left            =   3360
            TabIndex        =   63
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo Frete:"
            Height          =   195
            Index           =   30
            Left            =   5040
            TabIndex        =   62
            Top             =   240
            Width           =   765
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Placa:"
            Height          =   195
            Index           =   29
            Left            =   120
            TabIndex        =   61
            Top             =   1440
            Width           =   450
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Marca:"
            Height          =   195
            Index           =   28
            Left            =   1200
            TabIndex        =   60
            Top             =   840
            Width           =   495
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Volume:"
            Height          =   195
            Index           =   27
            Left            =   3360
            TabIndex        =   59
            Top             =   840
            Width           =   570
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Número:"
            Height          =   195
            Index           =   26
            Left            =   2280
            TabIndex        =   58
            Top             =   840
            Width           =   600
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Líquido:"
            Height          =   195
            Index           =   25
            Left            =   4440
            TabIndex        =   57
            Top             =   840
            Width           =   990
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Embalagem:"
            Height          =   195
            Index           =   24
            Left            =   5520
            TabIndex        =   56
            Top             =   840
            Width           =   1275
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Espécie:"
            Height          =   195
            Index           =   23
            Left            =   120
            TabIndex        =   55
            Top             =   840
            Width           =   615
         End
      End
      Begin VB.TextBox txtProduto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   5520
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtQuantidade 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3240
         TabIndex        =   29
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtValorTotalDaNota 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   28
         Top             =   3480
         Width           =   1335
      End
      Begin VB.TextBox txtDesconto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   27
         Top             =   3120
         Width           =   1335
      End
      Begin VB.TextBox txtZonaFranca 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   26
         Top             =   2760
         Width           =   1335
      End
      Begin VB.TextBox txtAcrescimo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   25
         Top             =   2400
         Width           =   1335
      End
      Begin VB.TextBox txtServico 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   24
         Top             =   2040
         Width           =   1335
      End
      Begin VB.TextBox txtValorTotalIPI 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   23
         Top             =   1680
         Width           =   1335
      End
      Begin VB.TextBox txtOutrasDespesas 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   22
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtSeguro 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   21
         Top             =   960
         Width           =   1335
      End
      Begin VB.TextBox txtFrete 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   20
         Top             =   600
         Width           =   1335
      End
      Begin VB.TextBox txtValorTotalProdutos 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   9120
         TabIndex        =   19
         Top             =   240
         Width           =   1335
      End
      Begin VB.Frame FrameFaturametno 
         Caption         =   "Impostos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   6855
         Begin VB.TextBox txtBaseICMS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   120
            TabIndex        =   40
            Top             =   480
            Width           =   1575
         End
         Begin VB.TextBox txtValorICMS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1680
            TabIndex        =   39
            Top             =   480
            Width           =   1695
         End
         Begin VB.TextBox txtBaseICMSSubs 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3360
            TabIndex        =   38
            Top             =   480
            Width           =   1695
         End
         Begin VB.TextBox txtValorICMSSubs 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5040
            TabIndex        =   37
            Top             =   480
            Width           =   1575
         End
         Begin VB.TextBox txtValorCSLL 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   4440
            TabIndex        =   36
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtValorISS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   120
            TabIndex        =   35
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtValorINSS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2280
            TabIndex        =   34
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtValorIRRF 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1200
            TabIndex        =   33
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtValorPIS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3360
            TabIndex        =   32
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtValorCofins 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   5520
            TabIndex        =   31
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor CSLL:"
            Height          =   195
            Index           =   13
            Left            =   4440
            TabIndex        =   46
            Top             =   840
            Width           =   840
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor COFINS:"
            Height          =   195
            Index           =   14
            Left            =   5520
            TabIndex        =   45
            Top             =   840
            Width           =   1035
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor PIS:"
            Height          =   195
            Index           =   15
            Left            =   3360
            TabIndex        =   44
            Top             =   840
            Width           =   825
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor INSS:"
            Height          =   195
            Index           =   16
            Left            =   2280
            TabIndex        =   43
            Top             =   840
            Width           =   825
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor IRRF:"
            Height          =   195
            Index           =   17
            Left            =   1200
            TabIndex        =   42
            Top             =   840
            Width           =   825
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor ISS:"
            Height          =   195
            Index           =   18
            Left            =   120
            TabIndex        =   41
            Top             =   840
            Width           =   705
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor ICMS Subs:"
            Height          =   195
            Index           =   22
            Left            =   5040
            TabIndex        =   18
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Base ICMS Subs:"
            Height          =   195
            Index           =   21
            Left            =   3360
            TabIndex        =   17
            Top             =   240
            Width           =   1245
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor ICMS:"
            Height          =   195
            Index           =   20
            Left            =   1680
            TabIndex        =   16
            Top             =   240
            Width           =   840
         End
         Begin VB.Label LabelFaturamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Base Cálculo ICMS:"
            Height          =   195
            Index           =   19
            Left            =   120
            TabIndex        =   15
            Top             =   240
            Width           =   1410
         End
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonFaturar 
         Height          =   495
         Index           =   1
         Left            =   8880
         TabIndex        =   88
         Top             =   3960
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         Caption         =   "Cancelar"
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
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Zona Franca (-)"
         Height          =   195
         Index           =   10
         Left            =   7890
         TabIndex        =   13
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Acréscimo (+)"
         Height          =   195
         Index           =   9
         Left            =   8025
         TabIndex        =   12
         Top             =   2400
         Width           =   960
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto (-)"
         Height          =   195
         Index           =   11
         Left            =   8115
         TabIndex        =   11
         Top             =   3120
         Width           =   870
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Serviço (+)"
         Height          =   195
         Index           =   8
         Left            =   8220
         TabIndex        =   10
         Top             =   2040
         Width           =   765
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total da Nota:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   12
         Left            =   7245
         TabIndex        =   9
         Top             =   3480
         Width           =   1740
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total IPI (+)"
         Height          =   195
         Index           =   7
         Left            =   7755
         TabIndex        =   8
         Top             =   1680
         Width           =   1230
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Despesas (+)"
         Height          =   195
         Index           =   6
         Left            =   7545
         TabIndex        =   7
         Top             =   1320
         Width           =   1440
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro (+)"
         Height          =   195
         Index           =   5
         Left            =   8250
         TabIndex        =   6
         Top             =   960
         Width           =   735
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Frete (+)"
         Height          =   195
         Index           =   4
         Left            =   8400
         TabIndex        =   5
         Top             =   600
         Width           =   585
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Produto (+)"
         Height          =   195
         Index           =   2
         Left            =   4680
         TabIndex        =   4
         Top             =   240
         Width           =   780
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total Produtos (+)"
         Height          =   195
         Index           =   3
         Left            =   7320
         TabIndex        =   3
         Top             =   240
         Width           =   1665
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quantidade"
         Height          =   195
         Index           =   1
         Left            =   2280
         TabIndex        =   2
         Top             =   240
         Width           =   825
      End
      Begin VB.Label LabelFaturamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total NF 1/1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   1725
      End
   End
End
Attribute VB_Name = "FaturamentoFaturarCalculos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If


        S_Message "Acionando Janela de Clientes..."
                  'Let VersaoWin = "V1.0.0.0 - Cadastro de Clientes"
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  'Me.Caption = VersaoWin
                  'HBSLoc.Menu_Empresas.Enabled = False
                  
         S_Message "Setar cores da janela"
                   Me.BackColor = RGB(192, 223, 239)
                           
                   Dim Controles As Control
                   For Each Controles In Me.Controls
                       If TypeOf Controles Is Frame Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is Label Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is CommandButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is OptionButton Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is ListBox Then Controles.BackColor = RGB(192, 223, 239)
                       If TypeOf Controles Is CheckBox Then Controles.BackColor = RGB(192, 223, 239)
                   Next
                   
                   'Botôes
                   Dim CountButton As Integer
                   For CountButton = 0 To mcroundbuttonFaturar.Count - 1
                       mcroundbuttonFaturar(CountButton).BackColor = RGB(192, 223, 239) ' RGB(218, 218, 186)
                   Next
                   'mcpbarProgressfReport.BackColor = RGB(192, 223, 239)
                   MSHFlexGridDuplicatas.BackColorBkg = RGB(192, 223, 239)
                  
                  Show

        S_Message "Verificando se existe arquivo..."
'                 If Not F_ResearchTables("Cadastro_Clientes") Then GoTo GoF_ResearchTables

'        S_Message "Estabelecendo conexão com o servidor de dados..."
'                  Let SqlViewCliente = "Select * " & _
'                                       "From Cadastro_Clientes " & _
'                                       "Where ((Cadastro_Clientes.FlagExclusao)=False) " & _
'                                       "Order By Cadastro_Clientes.Codigo"
                                            
'        S_Message "Configuraçao local..."
'                  Let FlagSave = False: S_Buttom "IO", FlagSave, Me
'                  SSTabClientes.Tab = 0
'                  StatusBarShotCut.Visible = IniToShowShortcutKeyboardKeys
'                  S_ShotCutKey IniToShowShortcutKeyboardKeys, rstClientes.AbsolutePosition, rstClientes.RecordCount, Me
'                  SSTabClientes.TabEnabled(1) = False
'                  SSTabClientes.TabEnabled(2) = False
'                  SSTabClientes.TabEnabled(3) = False
'                  SSTabClientes.TabEnabled(4) = False
'                  SSTabClientes.TabEnabled(5) = False
'
'        S_Message "Carregar combos"
'                  SCombos
'
'        S_Message "Lista de contatos e e-Mail - Cria o cabecalho..."
'                  With ListViewContatos
'                       .ColumnHeaders.Clear
'                       .ListItems.Clear
'                       .ColumnHeaders.Add , , "ID", 0
'                       .ColumnHeaders.Add , , "Tipo", 1300, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Telefone", 1900, lvwColumnRight
'                       .ColumnHeaders.Add , , "Nome do Contato", 3000, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Observação", 2800, lvwColumnLeft
'                  End With
'
'                  With ListViewEmail
'                       .ColumnHeaders.Clear
'                       .ListItems.Clear
'                       .ColumnHeaders.Add , , "ID", 0
'                       .ColumnHeaders.Add , , "Nome do Contato", 2500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "e-Mail", 3200, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Home Page", 3200, lvwColumnLeft
'                  End With
'
'                  With ListViewRepresentante
'                       .ColumnHeaders.Clear
'                       .ListItems.Clear
'                       .ColumnHeaders.Add , , "ID", 0
'                       .ColumnHeaders.Add , , "Representante", 2500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Valor", 1500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Percentual", 1500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Principal", 1500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Follow-Up", 1500, lvwColumnLeft
'                       .ColumnHeaders.Add , , "Observação", 3200, lvwColumnLeft
'                  End With
'
'        S_Message "Posicionamento de registro..."
'                  SPosicionamento

        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            'S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "Form_Load", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit
                        'S_ButtonOnOff Me, ToolBarMenu, StatusBarShotCut, False
                        Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub mcroundbuttonFaturar_Click(Index As Integer)
        Select Case Index
               Case 0
               Case 1: SToExit
        End Select
End Sub
