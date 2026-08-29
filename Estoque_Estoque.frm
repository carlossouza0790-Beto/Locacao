VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Estoque 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Entrada no estoque"
   ClientHeight    =   7545
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11550
   Icon            =   "Estoque_Estoque.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7545
   ScaleWidth      =   11550
   Begin VB.Frame FrameCliente 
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
      Height          =   6135
      Index           =   0
      Left            =   120
      TabIndex        =   37
      Top             =   960
      Width           =   10335
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   4920
         Picture         =   "Estoque_Estoque.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   1800
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   4560
         Picture         =   "Estoque_Estoque.frx":23DE
         Style           =   1  'Graphical
         TabIndex        =   71
         Top             =   1800
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   6620
         Picture         =   "Estoque_Estoque.frx":40D8
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   2160
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9640
         Picture         =   "Estoque_Estoque.frx":64AA
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonCadaster 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   9640
         Picture         =   "Estoque_Estoque.frx":887C
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   2
         Left            =   6240
         Picture         =   "Estoque_Estoque.frx":AC4E
         Style           =   1  'Graphical
         TabIndex        =   67
         Top             =   2160
         Width           =   375
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   9270
         Picture         =   "Estoque_Estoque.frx":C948
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   360
         Width           =   375
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridProdutos 
         Height          =   2295
         Left            =   120
         TabIndex        =   21
         Top             =   3720
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   4048
         _Version        =   393216
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin SimpleCombo.Combo ComboFornecedor 
         Height          =   315
         Left            =   1920
         TabIndex        =   3
         Top             =   1080
         Width           =   7335
         _ExtentX        =   12938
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
      Begin VB.TextBox txtValorICMSSubst 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4920
         MaxLength       =   12
         TabIndex        =   19
         Text            =   "0,00"
         Top             =   3240
         Width           =   975
      End
      Begin VB.TextBox txtBaseICMSSubs 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1920
         MaxLength       =   12
         TabIndex        =   18
         Text            =   "0,00"
         Top             =   3240
         Width           =   975
      End
      Begin VB.TextBox txtValorICMS 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4920
         MaxLength       =   12
         TabIndex        =   16
         Text            =   "0,00"
         Top             =   2880
         Width           =   975
      End
      Begin VB.TextBox txtBaseICMS 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1920
         MaxLength       =   12
         TabIndex        =   15
         Text            =   "0,00"
         Top             =   2880
         Width           =   975
      End
      Begin VB.TextBox txtICMS 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4920
         MaxLength       =   12
         TabIndex        =   13
         Text            =   "0,00"
         Top             =   2520
         Width           =   975
      End
      Begin VB.TextBox txtDespesas 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1920
         MaxLength       =   12
         TabIndex        =   12
         Text            =   "0,00"
         Top             =   2520
         Width           =   975
      End
      Begin VB.TextBox txtTotalNota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9120
         MaxLength       =   12
         TabIndex        =   20
         Text            =   "0,00"
         Top             =   3240
         Width           =   975
      End
      Begin VB.TextBox txtTotalProdutos 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9120
         MaxLength       =   12
         TabIndex        =   17
         Text            =   "0,00"
         Top             =   2880
         Width           =   975
      End
      Begin VB.TextBox txtTotalIPI 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9120
         MaxLength       =   12
         TabIndex        =   14
         Text            =   "0,00"
         Top             =   2520
         Width           =   975
      End
      Begin VB.TextBox txtDescontos 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9120
         MaxLength       =   12
         TabIndex        =   11
         Text            =   "0,00"
         Top             =   2160
         Width           =   975
      End
      Begin VB.TextBox txtISS 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9120
         MaxLength       =   12
         TabIndex        =   9
         Text            =   "0,00"
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtIRRF 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6030
         MaxLength       =   12
         TabIndex        =   8
         Text            =   "0,00"
         Top             =   1800
         Width           =   975
      End
      Begin SimpleCombo.Combo ComboCFOP 
         Height          =   315
         Left            =   1920
         TabIndex        =   7
         Top             =   1800
         Width           =   2655
         _ExtentX        =   4683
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
      Begin VB.TextBox txtSerie 
         Height          =   285
         Left            =   6030
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1440
         Width           =   975
      End
      Begin rdActiveDate.ActiveDate actDataEmissao 
         Height          =   315
         Left            =   3990
         TabIndex        =   5
         Top             =   1440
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
      Begin VB.TextBox txtNroNF 
         Height          =   285
         Left            =   1920
         MaxLength       =   6
         TabIndex        =   4
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox txtNroOS 
         Height          =   285
         Left            =   4200
         MaxLength       =   10
         TabIndex        =   2
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txtNroPedido 
         Height          =   285
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   1
         Top             =   720
         Width           =   975
      End
      Begin VB.ComboBox CboTipo 
         Height          =   315
         Left            =   3600
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   1695
      End
      Begin VB.TextBox vrtCodigo 
         Height          =   285
         Left            =   1920
         MaxLength       =   10
         TabIndex        =   62
         Top             =   360
         Width           =   975
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9270
         Picture         =   "Estoque_Estoque.frx":E642
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   1080
         Width           =   375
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
         TabIndex        =   39
         Top             =   1440
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox vrtIDEstoque 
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
         TabIndex        =   38
         Top             =   2520
         Visible         =   0   'False
         Width           =   240
      End
      Begin SimpleCombo.Combo ComboCusto 
         Height          =   315
         Left            =   1920
         TabIndex        =   10
         Top             =   2160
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
      Begin SimpleCombo.Combo ComboLocalEstoque 
         Height          =   315
         Left            =   6030
         TabIndex        =   64
         Top             =   360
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
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Local:"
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
         Index           =   19
         Left            =   5400
         TabIndex        =   66
         Top             =   360
         Width           =   600
      End
      Begin VB.Label LabelEstoque 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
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
         Left            =   690
         TabIndex        =   63
         Top             =   1080
         Width           =   1200
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor ICMS Subst."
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
         Index           =   16
         Left            =   3120
         TabIndex        =   61
         Top             =   3240
         Width           =   1800
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Base ICMS Subs.:"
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
         Index           =   15
         Left            =   120
         TabIndex        =   60
         Top             =   3240
         Width           =   1770
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor ICMS:"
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
         Index           =   14
         Left            =   3750
         TabIndex        =   59
         Top             =   2880
         Width           =   1170
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Base ICMS:"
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
         Index           =   13
         Left            =   750
         TabIndex        =   58
         Top             =   2880
         Width           =   1140
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total da Nota:"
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
         Index           =   12
         Left            =   7620
         TabIndex        =   57
         Top             =   3240
         Width           =   1455
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total dos Produtos:"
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
         Index           =   11
         Left            =   7110
         TabIndex        =   56
         Top             =   2880
         Width           =   1965
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Total de IPI:"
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
         Index           =   10
         Left            =   7815
         TabIndex        =   55
         Top             =   2520
         Width           =   1260
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Height          =   240
         Index           =   18
         Left            =   1065
         TabIndex        =   54
         Top             =   360
         Width           =   825
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descontos:"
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
         Index           =   7
         Left            =   7950
         TabIndex        =   53
         Top             =   2160
         Width           =   1125
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CFOP:"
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
         Index           =   5
         Left            =   1275
         TabIndex        =   52
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Despesas:"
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
         Index           =   17
         Left            =   870
         TabIndex        =   51
         Top             =   2520
         Width           =   1020
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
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
         Index           =   0
         Left            =   3030
         TabIndex        =   50
         Top             =   360
         Width           =   510
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Emissão:"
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
         Index           =   32
         Left            =   3105
         TabIndex        =   49
         Top             =   1440
         Width           =   870
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro da OS:"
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
         Index           =   31
         Left            =   3000
         TabIndex        =   48
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ICMS %:"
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
         Left            =   4050
         TabIndex        =   47
         Top             =   2520
         Width           =   870
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Série:"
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
         Index           =   6
         Left            =   5415
         TabIndex        =   46
         Top             =   1440
         Width           =   585
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "ISS:"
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
         Index           =   8
         Left            =   8640
         TabIndex        =   45
         Top             =   1800
         Width           =   435
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro do Pedido:"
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
         Index           =   1
         Left            =   435
         TabIndex        =   44
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "IRRF:"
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
         Index           =   9
         Left            =   5475
         TabIndex        =   43
         Top             =   1800
         Width           =   525
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Centro de Custo:"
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
         Left            =   180
         TabIndex        =   42
         Top             =   2160
         Width           =   1710
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro da NF:"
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
         Index           =   2
         Left            =   825
         TabIndex        =   41
         Top             =   1440
         Width           =   1065
      End
      Begin VB.Image imaEmpresa 
         Height          =   480
         Index           =   1000
         Left            =   120
         Picture         =   "Estoque_Estoque.frx":1033C
         Top             =   240
         Width           =   480
      End
   End
   Begin VB.PictureBox PictureBg 
      BackColor       =   &H0000FF00&
      Height          =   375
      Left            =   240
      ScaleHeight     =   315
      ScaleWidth      =   195
      TabIndex        =   33
      Top             =   4080
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6135
      Left            =   10560
      ScaleHeight     =   6135
      ScaleWidth      =   975
      TabIndex        =   22
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   23
         ToolTipText     =   "Ir para o próximo cliente."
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
         Picture         =   "Estoque_Estoque.frx":10F7E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   24
         ToolTipText     =   "Ir para a último cliente."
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
         Picture         =   "Estoque_Estoque.frx":11BD0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   25
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Estoque_Estoque.frx":12822
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   26
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Estoque_Estoque.frx":18444
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   27
         ToolTipText     =   "Exclusão do cliente."
         Top             =   2880
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
         Caption         =   ""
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
         Picture         =   "Estoque_Estoque.frx":19296
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   28
         ToolTipText     =   "Gravar ou Alterar um Cliente."
         Top             =   3480
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
         Caption         =   ""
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
         Picture         =   "Estoque_Estoque.frx":1B3D0
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   29
         ToolTipText     =   "Incluir uma novo Cliente."
         Top             =   4560
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Estoque_Estoque.frx":1B822
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   30
         ToolTipText     =   "Ir para a primeiro cliente."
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
         Picture         =   "Estoque_Estoque.frx":21AC8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   31
         ToolTipText     =   "Voltar para o cliente anterior."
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
         Picture         =   "Estoque_Estoque.frx":2271A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   32
         ToolTipText     =   "Sair do cadastro de Cliente."
         Top             =   5520
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Estoque_Estoque.frx":2336C
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   34
      Top             =   0
      Width           =   11550
      _ExtentX        =   20373
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontDescription {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Estoque_Estoque.frx":237BE
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10920
      TabIndex        =   36
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   7200
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Estoque_Estoque.frx":237DA
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   9360
      TabIndex        =   35
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   7200
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   11520
      Y1              =   7200
      Y2              =   7200
   End
End
Attribute VB_Name = "Estoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstEstoque As New ADODB.Recordset
Dim SqlViewEstoque As String
Dim VersaoWin  As String
Dim CountControl As Integer

Private Sub SToCadaster()
        Select Case Screen.ActiveControl.Name
               Case "ComboLocalEstoque": CommandButtonCadaster(3).Value = True
               Case "ComboFornecedor": CommandButtonCadaster(0).Value = True
               Case "ComboCFOP": CommandButtonCadaster(2).Value = True
               Case "ComboCusto": CommandButtonCadaster(1).Value = True
        End Select
End Sub

Private Sub SComboTipo(argString As String)
        Select Case argString
               Case "Entrada Manual"
                    LabelEstoque.Caption = "Fornecedor"
                    S_Message "Carregando Fornecedores..."
                              Dim cmdFornecedor As New ADODB.Command
                              Dim rstFornecedor As New ADODB.Recordset
                                  
                              Set cmdFornecedor.ActiveConnection = CnnConexao
                                  cmdFornecedor.CommandText = IIf(IniToShowComboCode, "SPFinanceiro_ReturnCadastroFornecedor_Code", "SPFinanceiro_ReturnCadastroFornecedor")
                              Set rstFornecedor = cmdFornecedor.Execute(, Array(EmpresaID), adCmdStoredProc)
                              With rstFornecedor
                                   If .RecordCount > 0 Then
                                      .MoveLast: .MoveFirst
                                      ComboFornecedor.DataArray = .GetRows(.RecordCount)
                                   End If
                                   rstFornecedor.Close
                                   Set rstFornecedor = Nothing
                                   Set cmdFornecedor = Nothing
                               End With
               Case "Saída Manual"
                    LabelEstoque.Caption = "   Cliente:"
                    S_Message "Carregando Clientes..."
                              Dim cmdCliente As New ADODB.Command
                              Dim rstCliente As New ADODB.Recordset
                                
                              Set cmdCliente.ActiveConnection = CnnConexao
                                  cmdCliente.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroCliente_Code", "SPVendas_ReturnCadastroCliente")
                              Set rstCliente = cmdCliente.Execute(, Array(EmpresaID), adCmdStoredProc)
                              With rstCliente
                                  If .RecordCount > 0 Then
                                     .MoveLast: .MoveFirst
                                     ComboFornecedor.DataArray = .GetRows(.RecordCount)
                                  End If
                                  rstCliente.Close
                                  Set rstCliente = Nothing
                                  Set cmdCliente = Nothing
                              End With
       End Select
       
       S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next
End Sub

Private Sub SExcluidoItemDoOrcamento()
          Dim xExcluir As String

          With MSHFlexGridProdutos
                .Col = 0: Let xExcluir = .Text
                .Col = 1: Let xExcluir = xExcluir & " - " & .Text

                If MsgBox(.Text & vbCrLf & "Deseja Realmente EXCLUIR este produto da Grade ?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                   "Pedido de Exclusão") = vbNo Then GoTo GoSExcluidoItemDoOrcamento
                   
                If .Rows = 1 Then
                   Dim CountFor As Integer
                   For CountFor = 0 To .Cols - 1
                       .TextMatrix(1, CountFor) = vbNullString
                   Next
                Else
                   .RemoveItem .Row
                End If
          End With

GoSExcluidoItemDoOrcamento:
                        S_EndOFMessage
End Sub

Private Sub STituloGrade()
        With MSHFlexGridProdutos
             .Clear
             .Rows = 2
             .Cols = 6
             
             .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .ColWidth(1) = 1500: .Text = "Produto": .ColAlignmentFixed(1) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
             .Col = 2: .ColWidth(2) = 4000: .Text = "Descrição": .ColAlignmentFixed(2) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
             .Col = 3: .ColWidth(3) = 1000: .Text = "Qtde": .ColAlignmentFixed(3) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
             .Col = 4: .ColWidth(4) = 1500: .Text = "Vl Unitário %": .ColAlignmentFixed(4) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
             .Col = 5: .ColWidth(5) = 1500: .Text = "Total": .ColAlignmentFixed(5) = flexAlignRightCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
             .BackColorFixed = &HC00000
        End With
End Sub

Private Sub SToLastRegister()
       If F_NavigateRegister(rstEstoque, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstEstoque, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstEstoque, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstEstoque, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToSave
        End If

        Dim IDEstoque As Long
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        
        If Trim(vrtIDEstoque.Text) <> vbNullString Then
           S_ErroBox "ATENÇÂO! Não é possível aplicar alteração na movimentação efetuada.", _
                     "Esta movimentação não poderá ser reutilizada.", _
                     "Tentativa de Reutilização do movimento."
           Exit Sub
        End If
        
        If MsgBox("Deseja realmente movimentar estoque ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

        S_Message "Consistencia dos dados..."
                  If Not FEstoque("CboTipo") Then GoTo GoSToSave
                  If Not FEstoque("LocalEstoque") Then GoTo GoSToSave
                  If Not FEstoque("Fornecedor") Then GoTo GoSToSave
                  If Not FEstoque("SomaGrade") Then GoTo GoSToSave
                  
        S_Message "Gravando"
                  With rstEstoque
                       If Trim(vrtIDEstoque.Text) = vbNullString Then
                          'Proximo código
                          If .RecordCount > 0 Then
                             .MoveLast
                             vrtCodigo.Text = !ID_Estoque + 1
                          Else
                             vrtCodigo.Text = 1
                          End If
                          .AddNew
                       Else
                          .Find "ID_Estoque=" & vrtIDEstoque.Text
                          If Not .EOF Then
                             MsgBox "Movimento existente!" & vbCrLf & _
                                    "Verifique sua movimentação no estoque para não haver erros de entrada ou saída", _
                                    vbExclamation, "Verificação de Movimentação no Estoque."
                             Exit Sub
                          End If
                       End If
                       
                       Rem *** GRAVANDO ***
                       !ID_Empresa = EmpresaID
                       !Codigo = vrtCodigo.Text
                       !Tipo = CboTipo.Text
                       !ID_LocalEstoque = ComboLocalEstoque.ID
                       !NroPedido = IIf(Trim(txtNroPedido.Text) = vbNullString, Null, txtNroPedido.Text)
                       !NroOS = IIf(Trim(txtNroOS.Text) = vbNullString, Null, txtNroOS.Text)
                       !ID_Fornecedor = ComboFornecedor.ID
                       !NroNF = IIf(Trim(txtNroNF.Text) = vbNullString, Null, txtNroNF.Text)
                       !Emissao = IIf(Trim(actDataEmissao.Text) = vbNullString, Null, actDataEmissao.Text)
                       !Serie = IIf(Trim(txtSerie.Text) = vbNullString, Null, txtSerie.Text)
                       !ID_CFOP = ComboCFOP.ID
                       !ValorIRRF = CDbl(IIf(Trim(txtIRRF.Text) = vbNullString, "0,00", txtIRRF.Text))
                       !ValorISS = CDbl(IIf(Trim(txtISS.Text) = vbNullString, "0,00", txtISS.Text))
                       !ID_CentroCusto = ComboCusto.ID
                       !ValorDescontos = CDbl(IIf(Trim(txtDescontos.Text) = vbNullString, "0,00", txtDescontos.Text))
                       !ValorDespesas = CDbl(IIf(Trim(txtDespesas.Text) = vbNullString, "0,00", txtDespesas.Text))
                       !TotalICMS = CDbl(IIf(Trim(txtICMS.Text) = vbNullString, "0,00", txtICMS.Text))
                       !TotalIPI = CDbl(IIf(Trim(txtTotalIPI.Text) = vbNullString, "0,00", txtTotalIPI.Text))
                       !BaseICMS = CDbl(IIf(Trim(txtBaseICMS.Text) = vbNullString, "0,00", txtBaseICMS.Text))
                       !ValorICMS = CDbl(IIf(Trim(txtValorICMS.Text) = vbNullString, "0,00", txtValorICMS.Text))
                       !TotalProdutos = CDbl(IIf(Trim(txtTotalProdutos.Text) = vbNullString, "0,00", txtTotalProdutos.Text))
                       !BaseICMSSubs = CDbl(IIf(Trim(txtBaseICMSSubs.Text) = vbNullString, "0,00", txtBaseICMSSubs.Text))
                       !ValorICMSSubs = CDbl(IIf(Trim(txtValorICMSSubst.Text) = vbNullString, "0,00", txtValorICMSSubst.Text))
                       !TotalNota = CDbl(IIf(Trim(txtTotalNota.Text) = vbNullString, "0,00", txtTotalNota.Text))
                       If IsNull(!DataCadastro) Then !DataCadastro = Date
                       .Update
                       Let IDEstoque = !ID_Estoque
                  End With

                  Rem *** ITEM **************************
                  S_Message "Gravando os detalhes do orçamento"
                            Dim rstEstoqueItens As New ADODB.Recordset
                            Dim rstControleEstoque As New ADODB.Recordset
                            
                            Set rstEstoqueItens = CreateObject("ADODB.RecordSet")
                            Set rstEstoqueItens.ActiveConnection = CnnConexao
                            rstEstoqueItens.Open "Select * From Estoque_EstoqueItens", , adOpenKeyset, adCmdTable
                            With MSHFlexGridProdutos
                                 For CountDetalhes = 1 To .Rows - 1
                                    If Trim(.TextMatrix(CountDetalhes, 0)) <> vbNullString Then
                                       rstEstoqueItens.AddNew
                                       rstEstoqueItens!ID_Empresa = EmpresaID
                                       rstEstoqueItens!ID_Estoque = IDEstoque
                                       rstEstoqueItens!ID_Produto = .TextMatrix(CountDetalhes, 0)
                                       rstEstoqueItens!Codigo = .TextMatrix(CountDetalhes, 1)
                                       rstEstoqueItens!Descricao = IIf(Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString, Null, .TextMatrix(CountDetalhes, 2))
                                       rstEstoqueItens!Quantidade = .TextMatrix(CountDetalhes, 3)
                                       rstEstoqueItens!ValorUnitario = CDbl(.TextMatrix(CountDetalhes, 4))
                                       rstEstoqueItens!Total = CDbl(.TextMatrix(CountDetalhes, 5))
                                       If IsNull(rstEstoqueItens!DataCadastro) Then rstEstoqueItens!DataCadastro = Date
                                       rstEstoqueItens.Update
                                       
                                       Rem *** ATUALIZA O CONTROLE ***
                                       Set rstControleEstoque = CreateObject("ADODB.RecordSet")
                                       Set rstControleEstoque.ActiveConnection = CnnConexao
                                       rstControleEstoque.Open "Select * From Estoque_ControleDeEstoque Where (((Estoque_ControleDeEstoque.FlagExclusao)=False) and ((Estoque_ControleDeEstoque.ID_Produto)=" & .TextMatrix(CountDetalhes, 0) & ") and ((Estoque_ControleDeEstoque.ID_LocalEstoque)=" & ComboLocalEstoque.ID & "))", , adOpenKeyset, adCmdTable
                                       If rstControleEstoque.RecordCount = 0 Then
                                          rstControleEstoque.AddNew
                                          rstControleEstoque!ID_Empresa = EmpresaID
                                          rstControleEstoque!ID_Produto = .TextMatrix(CountDetalhes, 0)
                                          rstControleEstoque!ID_LocalEstoque = ComboLocalEstoque.ID
                                          If CboTipo.Text = "Entrada Manual" Then
                                             rstControleEstoque!Empresa = CDbl(.TextMatrix(CountDetalhes, 3))
                                             rstControleEstoque!Disponivel = CDbl(.TextMatrix(CountDetalhes, 3))
                                             rstControleEstoque!Estoque = CDbl(.TextMatrix(CountDetalhes, 3))
                                          ElseIf CboTipo.Text = "Saída Manual" Then
                                                 rstControleEstoque!Empresa = -CDbl(.TextMatrix(CountDetalhes, 3))
                                                 rstControleEstoque!Disponivel = -CDbl(.TextMatrix(CountDetalhes, 3))
                                                 rstControleEstoque!Estoque = -CDbl(.TextMatrix(CountDetalhes, 3))
                                          End If
                                       Else
                                          rstControleEstoque!ID_Empresa = EmpresaID
                                          rstControleEstoque!ID_Produto = .TextMatrix(CountDetalhes, 0)
                                          rstControleEstoque!ID_LocalEstoque = ComboLocalEstoque.ID
                                          If CboTipo.Text = "Entrada Manual" Then
                                             rstControleEstoque!Empresa = rstControleEstoque!Empresa + CDbl(.TextMatrix(CountDetalhes, 3))
                                             rstControleEstoque!Disponivel = rstControleEstoque!Disponivel + CDbl(.TextMatrix(CountDetalhes, 3))
                                             rstControleEstoque!Estoque = rstControleEstoque!Estoque + CDbl(.TextMatrix(CountDetalhes, 3))
                                          ElseIf CboTipo.Text = "Saída Manual" Then
                                                 rstControleEstoque!Empresa = rstControleEstoque!Empresa - CDbl(.TextMatrix(CountDetalhes, 3))
                                                 rstControleEstoque!Disponivel = rstControleEstoque!Disponivel - CDbl(.TextMatrix(CountDetalhes, 3))
                                                 rstControleEstoque!Estoque = rstControleEstoque!Estoque - CDbl(.TextMatrix(CountDetalhes, 3))
                                          End If
                                       End If
                                       rstControleEstoque.Update
                                       rstControleEstoque.Close
                                       Set rstControleEstoque = Nothing
                                       Rem ***************************
                                    End If
                                 Next
                             End With
                             rstEstoqueItens.Close
                             Set rstEstoqueItens = Nothing
                   Rem ***********************************************
                   SToNew

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
   Select Case F_Err(Err.Number, "SToSave", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToExclude()

End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Estoque_Estoque|ID_Estoque/Fornecedor/NroNF|ID_Estoque/Fornecedor/NotaFiscal|1|2"
             .PassVarWhoSql = "SELECT Estoque_Estoque.ID_Estoque, Financeiro_CadastroFornecedor.Nome, Estoque_Estoque.NroNF " & _
                              "FROM Estoque_Estoque LEFT JOIN Financeiro_CadastroFornecedor ON Estoque_Estoque.ID_Fornecedor = Financeiro_CadastroFornecedor.ID_Fornecedor " & _
                              "WHERE (((Estoque_Estoque.FlagExclusao)=False) AND ((Estoque_Estoque.ID_Empresa)=" & EmpresaID & "))"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
End Sub

Private Sub SToSearchNumber()
          Dim Busca As String
          
          Let Busca = InputBox("Informe o código do Movimento.", "Busca pelo Código do Movimento.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstEstoque
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Estoque=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhuma Movimentação foi encontrada com o código pedido.", _
                                   "Refaça a busca ou chame o relatório e verifique se existe.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é código da Empresa.", _
                       "Busca cancelada..."
         End If
         
        S_EndOFMessage
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Estoque"
            .PassVarWhoOrder = "Codigo"
            .PassVarWhoTitule = "Relatório das Manutenções em estoque"
            .PassVarWhoCheck = "Selecione aqui todas as Manutenções"
            .PassVarWhoSql = "SELECT Estoque_Estoque.ID_Estoque, Financeiro_CadastroFornecedor.Nome " & _
                             "FROM Estoque_Estoque LEFT JOIN Financeiro_CadastroFornecedor ON Estoque_Estoque.ID_Fornecedor = Financeiro_CadastroFornecedor.ID_Fornecedor " & _
                             "WHERE (((Estoque_Estoque.FlagExclusao)=False) AND ((Estoque_Estoque.ID_Empresa)=" & EmpresaID & "))"
            .PassVarWhoFlag = True
            .PassVarWhoID = "ID_Estoque"
            .Show
        End With
End Sub

Private Sub SToKeyPress()
          Select Case Screen.ActiveControl.Name
                   Case "ComboLocalEstoque": CommandButtonTable(1).Value = True
                   Case "ComboFornecedor": CommandButtonTable(0).Value = True
                   Case "ComboCFOP": CommandButtonTable(3).Value = True
                   Case "ComboCusto": CommandButtonTable(2).Value = True
          End Select
End Sub

Private Function FEstoque(argString As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
        
        Select Case argString
               Case "NF"
                    If Trim(txtNroNF.Text) = vbNullString Then
                       S_ErroBox "Não foi informado o Número da Nota Fiscal.", _
                                 "Informe o número da nota fiscal ou do documento.", _
                                 "Validação de campo."
                       Let Flag = False
                    Else
                       With rstEstoque
                            .Find "NroNF=" & txtNroNF.Text
                            If Not .EOF Then
                               S_ErroBox "Esta nota já foi inserida.", _
                                         "O número desta nova foi utilizada para movimentar o estoque, informe outro número.", _
                                         "Validação de Duplicidade."
                               Let Flag = False
                            End If
                       End With
                    End If
               Case "SomaGrade"
                    Dim CountFor As Integer
                    Dim SomaTotal As Currency
                    
                    For CountFor = 1 To MSHFlexGridProdutos.Rows - 1
                        If MSHFlexGridProdutos.TextMatrix(CountFor, 1) <> vbNullString Then
                           Let SomaTotal = SomaTotal + CDbl(MSHFlexGridProdutos.TextMatrix(CountFor, 5))
                        End If
                    Next
                    If SomaTotal <> CDbl(txtTotalNota.Text) Then
                       S_ErroBox "A soma dos Itens esta diferente do valor Total da Nota.", _
                                 "Verifique se os itens foram digitados corretamente ou se o valor total da nota esta correto.", _
                                 "Validação de campos"
                       Let Flag = False
                    End If
               Case "CboTipo"
                    If Trim(CboTipo.Text) = vbNullString Then
                       S_ErroBox "Não foi informado o tipo de operação no estoque.", _
                                 "Informe o que deseja fazer no estoque.", _
                                 "Validação de campo."
                       Let Flag = False
                    End If
               Case "LocalEstoque"
                    If ComboLocalEstoque.ID = 0 Then
                       S_ErroBox "Não foi informado o Local do estoque que será movimentado.", _
                                 "Informe em qual estoque haverá a movimentação do estoque.", _
                                 "Validação de campo."
                       Let Flag = False
                    End If
               Case "Fornecedor"
                    If ComboFornecedor.ID = 0 Then
                       S_ErroBox "Não foi informado o " & IIf(CboTipo.Text = "Entrada Manual", "fornecedor", "cliente") & " do produto.", _
                                 "Informe o " & IIf(CboTipo.Text = "Entrada Manual", "fornecedor", "cliente") & " do produto.", _
                                 "Validação de campo."
                       Let Flag = False
                    End If
        End Select
        
        If Not Flag Then
            Select Case argString
                   Case "NF": txtNroNF.SetFocus
                   Case "SomaGrade": txtTotalNota.SetFocus
                   Case "CboTipo": CboTipo.SetFocus
                   Case "LocalEstoque": ComboLocalEstoque.SetFocus
                   Case "Fornecedor": ComboFornecedor.SetFocus
            End Select
        End If
        
        FEstoque = Flag
End Function

Private Sub SToLoad()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToLoad
        End If

        SToNew

        Rem *** CARREGANDO ***
        With rstEstoque
             If .RecordCount = 0 Then GoTo GoSToLoad

             S_Message "Cabeça do Orcamento..."
                       vrtIDEstoque.Text = !ID_Estoque
                       vrtCodigo.Text = !Codigo
                       If Not IsNull(!Tipo) Then CboTipo.Text = !Tipo
                       SComboTipo CboTipo.Text
                       If Not IsNull(!ID_LocalEstoque) Then ComboLocalEstoque.ID = !ID_LocalEstoque
                       If Not IsNull(!NroPedido) Then txtNroPedido.Text = !NroPedido
                       If Not IsNull(!NroOS) Then txtNroOS.Text = !NroOS
                       If Not IsNull(!ID_Fornecedor) Then ComboFornecedor.ID = !ID_Fornecedor
                       If Not IsNull(!NroNF) Then txtNroNF.Text = !NroNF
                       If Not IsNull(!Emissao) Then actDataEmissao.Text = !Emissao
                       If Not IsNull(!Serie) Then txtSerie.Text = !Serie
                       If Not IsNull(!ID_CFOP) Then ComboCFOP.ID = !ID_CFOP
                       If Not IsNull(!ValorIRRF) Then txtIRRF.Text = Format(!ValorIRRF, cMaskCurrency)
                       If Not IsNull(!ValorISS) Then txtISS.Text = Format(!ValorISS, cMaskCurrency)
                       If Not IsNull(!ID_CentroCusto) Then ComboCusto.ID = !ID_CentroCusto
                       If Not IsNull(!ValorDescontos) Then txtDescontos.Text = Format(!ValorDescontos, cMaskCurrency)
                       If Not IsNull(!ValorDespesas) Then txtDespesas.Text = Format(!ValorDespesas, cMaskCurrency)
                       If Not IsNull(!TotalICMS) Then txtICMS.Text = Format(!TotalICMS, cMaskCurrency)
                       If Not IsNull(!TotalIPI) Then txtTotalIPI.Text = Format(!TotalIPI, cMaskCurrency)
                       If Not IsNull(!BaseICMS) Then txtBaseICMS.Text = Format(!BaseICMS, cMaskCurrency)
                       If Not IsNull(!ValorICMS) Then txtValorICMS.Text = Format(!ValorICMS, cMaskCurrency)
                       If Not IsNull(!TotalProdutos) Then txtTotalProdutos.Text = Format(!TotalProdutos, cMaskCurrency)
                       If Not IsNull(!BaseICMSSubs) Then txtBaseICMSSubs.Text = Format(!BaseICMSSubs, cMaskCurrency)
                       If Not IsNull(!ValorICMSSubs) Then txtValorICMSSubst.Text = Format(!ValorICMSSubs, cMaskCurrency)
                       If Not IsNull(!TotalNota) Then txtTotalNota.Text = Format(!TotalNota, cMaskCurrency)
         End With
         Rem ***************************************

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEstoqueItens As New ADODB.Recordset
         Dim cmdEstoqueItens As New ADODB.Command
         
         Set cmdEstoqueItens.ActiveConnection = CnnConexao
             cmdEstoqueItens.CommandText = "SPEstoque_ReturnEstoque"
         Set rstEstoqueItens = cmdEstoqueItens.Execute(, Array(vrtIDEstoque.Text, EmpresaID), adCmdStoredProc)
         With rstEstoqueItens
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Produto
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                            MSHFlexGridProdutos.AddItem vbNullString
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEstoqueItens = Nothing
                Set cmdEstoqueItens = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos
         Rem *******************************************
         CboTipo.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   Select Case F_Err(Err.Number, "SToLoad", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToNew()
        Dim Controles As Control

        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                   For Each Controles In Me.Controls
                       If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                       If TypeOf Controles Is Combo Then Controles.ID = 0
                       If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
                   Next
                   STituloGrade
                   S_ShotCutKeyBaseboard rstEstoque.AbsolutePosition, rstEstoque.RecordCount, Me
                   CboTipo.SetFocus

        S_LockButton Me, False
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

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstEstoque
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

Private Sub SCombos()
        S_Message "Carregando Tipos de Movimento."
                  With CboTipo
                       .Clear
                       .AddItem "Entrada Manual"
                       .AddItem "Saída Manual"
                  End With

        S_Message "Carregando Local de estoque..."
                  Dim cmdLocal As New ADODB.Command
                  Dim rstLocal As New ADODB.Recordset
                  
                  Set cmdLocal.ActiveConnection = CnnConexao
                      cmdLocal.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnLocalEstoque_Code", "SPVendas_ReturnLocalEstoque")
                  Set rstLocal = cmdLocal.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstLocal
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboLocalEstoque.DataArray = .GetRows(.RecordCount)
                       End If
                       rstLocal.Close
                       Set rstLocal = Nothing
                       Set cmdLocal = Nothing
                  End With
                   
        S_Message "Carregando CFOP..."
                  Dim cmdCFOP As New ADODB.Command
                  Dim rstCFOP As New ADODB.Recordset
                  
                  Set cmdCFOP.ActiveConnection = CnnConexao
                      cmdCFOP.CommandText = "SPFaturamento_ReturnTabelaCFOP"
                  Set rstCFOP = cmdCFOP.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCFOP
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCFOP.DataArray = .GetRows(.RecordCount)
                       End If
                       rstCFOP.Close
                       Set rstCFOP = Nothing
                       Set cmdCFOP = Nothing
                  End With
                   
        S_Message "Carregando Centro de Custo..."
                  Dim cmdCentroCusto As New ADODB.Command
                  Dim rstCentroCusto As New ADODB.Recordset
                  
                  Set cmdCentroCusto.ActiveConnection = CnnConexao
                      cmdCentroCusto.CommandText = IIf(IniToShowComboCode, "SPVendas_ReturnCadastroSubGrupo_Code", "SPVendas_ReturnCadastroSubGrupo")
                  Set rstCentroCusto = cmdCentroCusto.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstCentroCusto
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboCusto.DataArray = .GetRows(.RecordCount)
                       End If
                       rstCentroCusto.Close
                       Set rstCentroCusto = Nothing
                       Set cmdCentroCusto = Nothing
                  End With

        S_EndOFMessage
End Sub

Private Sub actDataEmissao_Change()
        S_LockButton Me, True
End Sub

Private Sub actDataEmissao_GotFocus()
        With actDataEmissao
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtSerie.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub

Private Sub CboTipo_Change()
        S_LockButton Me, True
End Sub

Private Sub CboTipo_GotFocus()
        With CboTipo
             '.SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub CboTipo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEstoque("CboTipo") Then ComboLocalEstoque.SetFocus
        End If
End Sub

Private Sub CboTipo_LostFocus()
        CboTipo.BackColor = IniColorLostFocus
        If Trim(CboTipo.Text) <> vbNullString Then
           SComboTipo CboTipo
        End If
End Sub

Private Sub ComboCFOP_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtIRRF.SetFocus
End Sub

Private Sub ComboCusto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtDescontos.SetFocus
End Sub

Private Sub ComboFornecedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEstoque("Fornecedor") Then txtNroNF.SetFocus
        End If
End Sub

Private Sub ComboLocalEstoque_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEstoque("LocalEstoque") Then txtNroPedido.SetFocus
        End If
End Sub

Private Sub CommandButtonCadaster_Click(Index As Integer)
        Select Case Index
               Case 0
                    If CboTipo.Text = "Entrada Manual" Then
                        If ComboFornecedor.ID > 0 Then
                           Cadastro_Fornecedor.txtAutomatico.Text = ComboFornecedor.ID
                        Else
                           Cadastro_Fornecedor.Show
                        End If
                    ElseIf CboTipo.Text = "Saída Manual" Then
                           If ComboFornecedor.ID > 0 Then
                              VendasClientes.txtAutomatico.Text = ComboFornecedor.ID
                           Else
                              VendasClientes.Show
                           End If
                    End If
               Case 1
                    If ComboCusto.ID > 0 Then
                       Cadastro_GruposSubGrupo.txtAutomatico.Text = ComboCusto.ID
                    Else
                       Cadastro_GruposSubGrupo.Show
                    End If
               Case 2
                    If ComboCFOP.ID > 0 Then
                       'FaturamentoTabelaCFOP.txtAutomatico.Text = ComboCFOP.ID
                    Else
                       'FaturamentoTabelaCFOP.Show
                    End If
               Case 3
                    If ComboLocalEstoque.ID > 0 Then
                       VendasProdutoLocalEstoque.txtAutomatico.Text = ComboLocalEstoque.ID
                    Else
                       VendasProdutoLocalEstoque.Show
                    End If
        End Select
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
            Select Case Index
                   Case 0
                        If CboTipo.Text = "Entrada Manual" Then
                           .PassVarWhoParameters = "Financeiro_CadastroFornecedor|ID_Fornecedor/Fantasia/Nome|ID_Fornecedor/Apelido/Nome|1|2"
                           .PassVarWhoForm = Me.Name
                           .PassVarWhoField = "ComboFornecedor"
                        ElseIf CboTipo.Text = "Saída Manual" Then
                               .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/Fantasia/Nome|ID_Cliente/Apelido/Nome|1|2"
                               .PassVarWhoForm = Me.Name
                               .PassVarWhoField = "ComboFornecedor"
                        End If
                   Case 1
                        .PassVarWhoParameters = "Vendas_ProdutosLocalEstoque|ID_LocalEstoque/Fantasia/Nome|ID_LocalEstoque/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboLocalEstoque"
                   Case 3
                        .PassVarWhoParameters = "Faturamento_TabelaCFOP|ID_CFOP/CFOP/DescricaoResumida|ID_CFOP/CFOP/DescricaoResumida|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboCFOP"
                   Case 2
                        .PassVarWhoParameters = "Vendas_CadastroSubGrupos|ID_SubGrupo/Codigo/SubGrupo|ID_SubGrupo/Código/SubGrupo|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboCusto"
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                   Case vbKeyF2: SToCadaster
                   Case vbKeyF3: SToKeyPress
                   Case vbKeyF4: SToReport
                   Case vbKeyF5
                        If Shift = 1 Then
                           SToSearchNumber
                        Else
                           SToSearch
                        End If
                   Case vbKeyF7: SToSave
                   Case vbKeyF8: SToNew
                   Case vbKeyEscape: SToExit
                   Case vbKeyHome: If Shift = 1 Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                   Case vbKeyEscape: SToExit
                   Case vbKeyControl
                        If Shift = 1 Then
                            Let CountControl = CountControl + 1
                            Select Case CountControl
                                   Case 0: CboTipo.SetFocus
                                   Case 1: MSHFlexGridProdutos.SetFocus
                                   Case Else
                                        Let CountControl = 0
                                        CboTipo.SetFocus
                            End Select
                        End If
        End Select
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           On Error GoTo 0
        Else
           On Error GoTo errGoForm_Load
        End If

        S_Message "Acionando Janela de Estoque..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  HBSLoc.Menu_Empresas.Enabled = False
                  S_Windows Me, "Manutenção no Estoque.", "Estoque", False, True
                  vrtCodigo.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Estoque_Estoque") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewEstoque = "Select * " & _
                                       "From Estoque_Estoque " & _
                                       "Where (((Estoque_Estoque.FlagExclusao)=False) and ((Estoque_Estoque.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Clientes..."
                  Set rstEstoque = CreateObject("ADODB.RecordSet")
                  Set rstEstoque.ActiveConnection = CnnConexao
                  rstEstoque.Open SqlViewEstoque, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstEstoque.AbsolutePosition, rstEstoque.RecordCount, Me
                  STituloGrade

        S_Message "Carregar combos"
                  SCombos

        S_Message "Posicionamento de registro..."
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
        If IniToShowWindowsWithEffect Then Call S_ImplodeForm(Me, 2, 500, 1)

        rstEstoque.Close
        Set rstEstoque = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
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

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub MSHFlexGridProdutos_Click()
        S_ToMarkActiveCell MSHFlexGridProdutos.Col, MSHFlexGridProdutos.Row, MSHFlexGridProdutos
End Sub

Private Sub MSHFlexGridProdutos_DblClick()
        SExcluidoItemDoOrcamento
End Sub

Private Sub MSHFlexGridProdutos_GotFocus()
        S_LockButton Me, True
End Sub

Private Sub MSHFlexGridProdutos_KeyPress(KeyAscii As Integer)
        On Error GoTo errMSHFlexGridProdutosKeyPress

        With MSHFlexGridProdutos
             Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                    Case vbKeyReturn
                         Select Case .Col
                                Case 1 'Código
                                     If Trim(.Text) = vbNullString Then
                                        mcroundbuttonMenu(7).SetFocus
                                     Else
                                        Dim rstProduto As New ADODB.Recordset
                                        Dim cmdProduto As New ADODB.Command
                                        
                                        Set cmdProduto.ActiveConnection = CnnConexao
                                            cmdProduto.CommandText = "SPVendas_ReturnCadastroProdutosCompleto"
                                        Set rstProduto = cmdProduto.Execute(, Array(.Text, EmpresaID), adCmdStoredProc)
                                        If rstProduto.RecordCount > 0 Then
                                           rstProduto.MoveLast
                                           rstProduto.MoveFirst
                                           .TextMatrix(.Row, 0) = rstProduto!ID_Produto
                                           If Not IsNull(rstProduto!DescricaoResumida) Then .TextMatrix(.Row, 2) = rstProduto!DescricaoResumida
                                           .Col = 3: .SetFocus
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                        Else
                                           S_ErroBox "Produto não foi localizado...", _
                                                     "O código do produto informado não foi localizado no cadastro de produto.  verifique se realmente existe pelo cadastro de produtos.", _
                                                     "Não foi localizada a peça."
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                        End If
                                        rstProduto.Close
                                        Set rstProduto = Nothing
                                        Set cmdProduto = Nothing
                                     End If
                                Case 2 'Descrição
                                     .Col = 3
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                Case 3 'Qtde
                                     If Trim(.Text) = vbNullString Then .Text = 1
                                     .Col = 4
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                Case 4 'Unitario
                                     If Trim(.Text) = vbNullString Then
                                        S_ErroBox "Não informado o valor unitário do Produto", _
                                                  "Informe um valor que corresponda ao valor unitário do produto.", _
                                                  "Validação de campos."
                                        .Col = 4
                                        .SetFocus
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                     Else
                                        .Col = 5
                                        .TextMatrix(.Row, 5) = Format(CDbl(.TextMatrix(.Row, 4) * .TextMatrix(.Row, 3)), cMaskCurrency)
                                        S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                     End If
                                Case 5 'Total
                                     If .Row <= .Rows - 1 Then
                                        .Row = .Rows - 1
                                        .Col = 1
                                        If .Text <> vbNullString Then .AddItem vbNullString
                                     End If

                                     S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridProdutos
 
                                     .SetFocus
                                     .Row = .Rows - 1
                                     .Col = 1
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                     .SetFocus

                                     SLastLine MSHFlexGridProdutos
                              End Select
                         Case vbKeyBack
                              If .Col <> 2 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridProdutos
                                    .Text = Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 3 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                          Case Else
                               If .Col = 1 Or .Col >= 3 Or .Col = 4 Or .Col = 5 Then .Text = .Text + Chr(KeyAscii)
                   End Select
            End With

            Exit Sub

GoMSHFlexGridProdutos:
               MSHFlexGridProdutos.Col = 0: MSHFlexGridProdutos.Row = 1
               S_ToMarkActiveCell MSHFlexGridProdutos.Col, MSHFlexGridProdutos.Row, MSHFlexGridProdutos
               MSHFlexGridProdutos.SetFocus

               S_EndOFMessage
               Exit Sub

errMSHFlexGridProdutosKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub

Private Sub MSHFlexGridProdutos_KeyUp(KeyCode As Integer, Shift As Integer)
          KeyCode = Asc(UCase(Chr(KeyCode)))

          Select Case KeyCode
                   Case vbKeyDelete
                        SExcluidoItemDoOrcamento
                        MSHFlexGridProdutos.SetFocus
          End Select
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca ..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   If rstEstoque.RecordCount > 0 Then rstEstoque.MoveFirst
                   rstEstoque.Find "ID_Estoque=" & txtAutomatico.Text
                   If Not rstEstoque.EOF Then SToLoad
                End If
                
        S_EndOFMessage
End Sub

Private Sub txtBaseICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtBaseICMS_GotFocus()
        With txtBaseICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtValorICMS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtBaseICMS_LostFocus()
        txtBaseICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtBaseICMSSubs_Change()
        S_LockButton Me, True
End Sub

Private Sub txtBaseICMSSubs_GotFocus()
        With txtBaseICMSSubs
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseICMSSubs_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtValorICMSSubst.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtBaseICMSSubs_LostFocus()
        txtBaseICMSSubs.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescontos_Change()
        S_LockButton Me, True
End Sub

Private Sub txtDescontos_GotFocus()
        With txtDescontos
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescontos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtDespesas.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtDescontos_LostFocus()
        txtDescontos.BackColor = IniColorLostFocus
End Sub

Private Sub txtDespesas_Change()
        S_LockButton Me, True
End Sub

Private Sub txtDespesas_GotFocus()
        With txtDespesas
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDespesas_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtICMS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtDespesas_LostFocus()
        txtDespesas.BackColor = IniColorLostFocus
End Sub

Private Sub txtICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtICMS_GotFocus()
        With txtICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtTotalIPI.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtICMS_LostFocus()
        txtICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtIRRF_Change()
        S_LockButton Me, True
End Sub

Private Sub txtIRRF_GotFocus()
        With txtIRRF
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtIRRF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtISS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtIRRF_LostFocus()
        txtIRRF.BackColor = IniColorLostFocus
End Sub

Private Sub txtISS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtISS_GotFocus()
        With txtISS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtISS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           ComboCusto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtISS_LostFocus()
        txtISS.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroNF_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNroNF_GotFocus()
        With txtNroNF
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNroNF_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEstoque("NF") Then actDataEmissao.SetFocus
        End If
End Sub

Private Sub txtNroNF_LostFocus()
        txtNroNF.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroOS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNroOS_GotFocus()
        With txtNroOS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNroOS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboFornecedor.SetFocus
End Sub

Private Sub txtNroOS_LostFocus()
        txtNroOS.BackColor = IniColorLostFocus
End Sub

Private Sub txtNroPedido_Change()
        S_LockButton Me, True
End Sub

Private Sub txtNroPedido_GotFocus()
        With txtNroPedido
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNroPedido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNroOS.SetFocus
End Sub

Private Sub txtNroPedido_LostFocus()
        txtNroPedido.BackColor = IniColorLostFocus
End Sub

Private Sub txtSerie_Change()
        S_LockButton Me, True
End Sub

Private Sub txtSerie_GotFocus()
        With txtSerie
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtSerie_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboCFOP.SetFocus
End Sub

Private Sub txtSerie_LostFocus()
        txtSerie.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalIPI_Change()
        S_LockButton Me, True
End Sub

Private Sub txtTotalIPI_GotFocus()
        With txtTotalIPI
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtBaseICMS.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTotalIPI_LostFocus()
        txtTotalIPI.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalNota_Change()
        S_LockButton Me, True
End Sub

Private Sub txtTotalNota_GotFocus()
        With txtTotalNota
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalNota_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With MSHFlexGridProdutos
                .Row = 1: .Col = 1
                .SetFocus
           End With
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTotalNota_LostFocus()
        txtTotalNota.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalProdutos_Change()
        S_LockButton Me, True
End Sub

Private Sub txtTotalProdutos_GotFocus()
        With txtTotalProdutos
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalProdutos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtBaseICMSSubs.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTotalProdutos_LostFocus()
        txtTotalProdutos.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorICMS_Change()
        S_LockButton Me, True
End Sub

Private Sub txtValorICMS_GotFocus()
        With txtValorICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtTotalProdutos.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorICMS_LostFocus()
        txtValorICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorICMSSubst_Change()
        S_LockButton Me, True
End Sub

Private Sub txtValorICMSSubst_GotFocus()
        With txtValorICMSSubst
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorICMSSubst_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtTotalNota.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorICMSSubst_LostFocus()
        txtValorICMSSubst.BackColor = IniColorLostFocus
End Sub

Private Sub vrtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
        End If
End Sub
