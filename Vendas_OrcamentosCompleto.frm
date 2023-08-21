VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Orcamento_EquipamentosCompleto 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Orçamento Completo"
   ClientHeight    =   8625
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15945
   Icon            =   "Vendas_OrcamentosCompleto.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8625
   ScaleWidth      =   15945
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameOrcamento 
      Height          =   7815
      Index           =   0
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   11655
      Begin VB.TextBox txtDiasContrato 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   2280
         MaxLength       =   20
         TabIndex        =   62
         ToolTipText     =   "Dias para"
         Top             =   3600
         Width           =   735
      End
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5760
         MaxLength       =   50
         TabIndex        =   44
         ToolTipText     =   "Observação"
         Top             =   2760
         Width           =   4695
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   9960
         Picture         =   "Vendas_OrcamentosCompleto.frx":0C9A
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   1680
         Width           =   495
      End
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   1
         Left            =   10080
         Picture         =   "Vendas_OrcamentosCompleto.frx":2994
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtEntrega 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1560
         MaxLength       =   80
         TabIndex        =   41
         ToolTipText     =   "Observação"
         Top             =   2760
         Width           =   2655
      End
      Begin VB.TextBox txtFone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5640
         MaxLength       =   50
         TabIndex        =   40
         Tag             =   "C"
         Top             =   1320
         Width           =   4815
      End
      Begin VB.TextBox TxtAosCuidados 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   39
         Tag             =   "C"
         Top             =   1320
         Width           =   2775
      End
      Begin VB.TextBox TxtValorFrete 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   38
         ToolTipText     =   "Valor do Frete"
         Top             =   2400
         Width           =   2625
      End
      Begin VB.TextBox txtObra 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   90
         TabIndex        =   37
         Tag             =   "C"
         Top             =   1680
         Width           =   8415
      End
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   90
         TabIndex        =   36
         Tag             =   "C"
         Top             =   240
         Width           =   8535
      End
      Begin VB.TextBox txtFaturamento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   5760
         MaxLength       =   80
         TabIndex        =   35
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   4695
      End
      Begin VB.TextBox txtObservação 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Height          =   300
         Left            =   1560
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   34
         ToolTipText     =   "Observação"
         Top             =   3120
         Width           =   8895
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   5640
         MaxLength       =   50
         TabIndex        =   33
         Tag             =   "C"
         Top             =   960
         Width           =   4815
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   90
         TabIndex        =   32
         Tag             =   "C"
         Top             =   600
         Width           =   8895
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   31
         Tag             =   "C"
         Top             =   960
         Width           =   2775
      End
      Begin VB.TextBox txtIDCliente 
         Height          =   375
         Left            =   10680
         TabIndex        =   30
         Top             =   240
         Visible         =   0   'False
         Width           =   615
      End
      Begin SimpleCombo.Combo ComboVendedor 
         Height          =   315
         Left            =   1560
         TabIndex        =   45
         Top             =   2040
         Width           =   8895
         _ExtentX        =   15690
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridOrcamento 
         Height          =   3495
         Left            =   120
         TabIndex        =   61
         ToolTipText     =   "Grade de Equipamentos.  Clique duas vezes para excluir um equipamento."
         Top             =   4080
         Width           =   11340
         _ExtentX        =   20003
         _ExtentY        =   6165
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Dias:"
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
         Left            =   840
         TabIndex        =   63
         Top             =   3600
         Width           =   495
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Left            =   4950
         TabIndex        =   59
         Top             =   2760
         Width           =   690
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entrega:"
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
         TabIndex        =   58
         Top             =   2760
         Width           =   855
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fone:"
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
         Left            =   4995
         TabIndex        =   57
         Top             =   1320
         Width           =   570
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "A/C:"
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
         Left            =   1005
         TabIndex        =   56
         Top             =   1320
         Width           =   450
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Equipamentos"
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
         Height          =   435
         Index           =   0
         Left            =   -720
         TabIndex        =   55
         Top             =   3600
         Width           =   11400
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Frete:"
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
         Left            =   345
         TabIndex        =   54
         Top             =   2400
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Faturamento:"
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
         Index           =   27
         Left            =   4290
         TabIndex        =   53
         Top             =   2400
         Width           =   1350
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obs.:"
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
         Left            =   915
         TabIndex        =   52
         Top             =   3120
         Width           =   540
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   18
         Left            =   4800
         TabIndex        =   51
         Top             =   960
         Width           =   750
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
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
         Index           =   4
         Left            =   960
         TabIndex        =   50
         Top             =   1560
         Width           =   645
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         Index           =   0
         Left            =   450
         TabIndex        =   49
         Top             =   600
         Width           =   1005
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Vendedor:"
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
         Left            =   435
         TabIndex        =   48
         Top             =   2040
         Width           =   1020
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra:"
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
         Left            =   885
         TabIndex        =   47
         Top             =   1680
         Width           =   555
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
         Left            =   720
         TabIndex        =   46
         Top             =   240
         Width           =   765
      End
   End
   Begin VB.Frame Frame1 
      Height          =   7815
      Left            =   11640
      TabIndex        =   15
      Top             =   0
      Width           =   2535
      Begin VB.TextBox vrtStatus 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   17
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   1560
         Width           =   2055
      End
      Begin VB.TextBox vrtElaborado 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   16
         ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
         Top             =   2160
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   11
         Left            =   825
         TabIndex        =   28
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label LabelTotalFrete 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   27
         Top             =   4080
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Deslocamento:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   120
         TabIndex        =   26
         Top             =   3840
         Width           =   2265
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   0
         X2              =   2400
         Y1              =   2640
         Y2              =   2640
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Elaborado:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   13
         Left            =   600
         TabIndex        =   25
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento Nº:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   24
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label LabelCodigo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   375
         Left            =   240
         TabIndex        =   23
         ToolTipText     =   "Número do Orçamento."
         Top             =   480
         Width           =   2055
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Data Atual"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   22
         ToolTipText     =   "Data atual do orçamento."
         Top             =   960
         Width           =   2070
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Equipamentos:"
         BeginProperty Font 
            Name            =   "Verdana"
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
         Left            =   120
         TabIndex        =   21
         Top             =   3000
         Width           =   2265
      End
      Begin VB.Label LabelTotalEquipamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   20
         Top             =   3360
         Width           =   2010
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Orçamento:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   10
         Left            =   120
         TabIndex        =   19
         Top             =   4680
         Width           =   1920
      End
      Begin VB.Label LabelTotalOrcamento 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   120
         TabIndex        =   18
         Top             =   4920
         Width           =   2010
      End
   End
   Begin VB.TextBox txtAutomatico 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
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
      Left            =   1080
      MaxLength       =   20
      TabIndex        =   14
      Top             =   7440
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox vrtIDOrcamento 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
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
      TabIndex        =   13
      Top             =   7440
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtAutoElaboracao 
      BackColor       =   &H000000C0&
      DataField       =   "Cnpj"
      DataSource      =   "datCliente"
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
      Left            =   2040
      MaxLength       =   20
      TabIndex        =   12
      Top             =   7440
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   14280
      ScaleHeight     =   6735
      ScaleWidth      =   1455
      TabIndex        =   0
      Top             =   120
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   960
         TabIndex        =   1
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
         Picture         =   "Vendas_OrcamentosCompleto.frx":468E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   960
         TabIndex        =   2
         ToolTipText     =   "Ir para a último registro"
         Top             =   120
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
         Picture         =   "Vendas_OrcamentosCompleto.frx":4866
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Relatorio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":4A6F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Pesquisa  Orçamento de Equipamentos"
         Top             =   1920
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Pesquisa"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":4C6F
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Excluir o  Orçamento de Equipamentos"
         Top             =   2640
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Excluir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":4E75
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um  Orçamento de Equipamentos"
         Top             =   3360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":5074
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Novo Orçamento de Equipamentos"
         Top             =   4080
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":5269
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Sair do Orçamento de Equipamentos"
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":544E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Ir para o primeiro registro"
         Top             =   120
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
         Picture         =   "Vendas_OrcamentosCompleto.frx":5642
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   10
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
         Picture         =   "Vendas_OrcamentosCompleto.frx":584E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   11
         ToolTipText     =   "Cliente fechou o Orçamento"
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Aprovar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_OrcamentosCompleto.frx":5A28
         BackColor       =   14215660
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   13680
      TabIndex        =   60
      Top             =   8040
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
      Picture         =   "Vendas_OrcamentosCompleto.frx":5C3A
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   15960
      Y1              =   7920
      Y2              =   7920
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Vendas_OrcamentosCompleto.frx":5E23
      Top             =   8040
      Width           =   5700
   End
End
Attribute VB_Name = "Orcamento_EquipamentosCompleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstOrcamento As New ADODB.Recordset
Dim rstOrcamentoEquipamento As New ADODB.Recordset
Dim sqlOrcamento As String
Dim sqlOrcamentoEquipamento As String
Dim sqlOrcamentoAcessorio As String
Dim rstEquipamento As New ADODB.Recordset
Dim cmdEquipamento As New ADODB.Command
Dim CNPJ As String
Dim IE As String
Dim IDOrcamento As Long
Dim FlagEquipamentoValor As Boolean
Dim FlagAcessorio As Boolean
Dim CountLine As Long
Dim VersaoWin As String
Dim axUltimaFatura As Long

Private Sub SCombos()
                          
        S_Message "Carregando Vendedores"
                  Dim rstVendedores As New ADODB.Recordset
                  Dim cmdVendedores As New ADODB.Command
                  
                  Set cmdVendedores.ActiveConnection = CnnConexao
                      cmdVendedores.CommandText = "Pesquisa_Representante"
                  Set rstVendedores = cmdVendedores.Execute(, , adCmdStoredProc)
                  With rstVendedores
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboVendedor.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstVendedores = Nothing
                       Set cmdVendedores = Nothing
                  End With
                  
      
                  
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
         On Error Resume Next
        
          With rstOrcamento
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

Private Sub SToSearchNumber()
          Dim Busca As String

          Let Busca = InputBox("Informe o número do Orçamento que deseja localizar.", "Busca pelo Número do Orçamento.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstOrcamento
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_OrcamentoEquipamentos=" & Busca
                     If Not .EOF Then
                        SToLoad
                     Else
                         S_ErroBox "Nenhum Orçamento foi encontrado com o número Orçamento.", _
                                   "Refaça a busca ou chame relatórios e verique se existe o Orçamento que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                           "O que foi informado não é número de Orçamento.", _
                           "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub




Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            Select Case Index
                   Case 0 'Cliente
                        .PassVarWhoParameters = "Cadastro_Clientes|ID_Cliente/Fantasia/Nome|ID_Cliente/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboCliente"
                   Case 1 'Obra
                        .PassVarWhoParameters = "Vendas_CadastroObras|ID_Obras/Fantasia/Nome|ID_Obras/Fantasia/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboObra"
                   Case 2 'Estoque
                        .PassVarWhoParameters = "Vendas_ProdutosLocalEstoque|ID_LocalEstoque/Fantasia/Nome|ID_LocalEstoque/Apelido/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboEstoque"
                   Case 3 'Contato
                        .PassVarWhoParameters = "Vendas_CadastroContrato|ID_Contrato/Nome|ID_Contrato/Nome|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "comboContrato"
                 
            End Select
            .Show
        End With

        S_EndOFMessage
End Sub

Private Sub ComboVendedor_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtValorFrete.SetFocus
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
         Select Case Index
               Case 0
                        With ToolsSensitiveSearchCadastros
                               .PassVarWhoForm = Me.Name
                               .PassVarWhoField = "Obra"
                               .Show
                        End With
               Case 1
                        With ToolsSensitiveSearchCadastros
                                .PassVarWhoForm = Me.Name
                                .PassVarWhoField = "Cliente"
                                .Show
                         End With
        End Select
        S_EndOFMessage
End Sub


Private Sub LabelTotalOrcamento_Change()
        mcroundbuttonMenu(7).Enabled = CDbl(LabelTotalOrcamento.Caption) > 0
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 12: SCalculoTotalNaGrade
               Case 10:
                     
                     If vrtStatus.Text = "APROVADO" Then
                         S_ErroBox "Este Orçamento já foi APROVADO.", "Orçamento APROVADO ", "Verificação de Dados..."
                         Exit Sub
                     End If
                     If Trim(vrtIDOrcamento.Text) = vbNullString Then
                        S_ErroBox "Não existe Orçamento carregado no momento.", _
                                  "Carregue o Orçamento que deseja Fechar.", _
                                  "Fechamento cancelado..."
                        Exit Sub
                     End If
                     If MsgBox("Confirma Aprovação do Orçamento?", _
                               vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                               "Fechar Orçamento...") = vbNo Then GoTo GoSToNaoFechar
                     
                     rstOrcamento.Find "ID_OrcamentoEquipamentos=" & vrtIDOrcamento.Text
                     If Not rstOrcamento.EOF Then
                        rstOrcamento!FlagAprovado = True
                        rstOrcamento.Update
                        vrtStatus.Text = "APROVADO"
                        vrtStatus.BackColor = vbGreen
                        MsgBox "Orçamento aprovado Sucesso. ", vbExclamation, "Verificação de Dados..."
                     Else
                        MsgBox "Orçamento não foi aprovado. Erro ao atualizar Status do Orçamento ", vbExclamation, "Verificação de Dados..."
                     End If
                     
                     
                     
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
        
GoSToNaoFechar:
        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_GotFocus()
        S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
End Sub

Private Sub MSHFlexGridOrcamento_KeyUp(KeyCode As Integer, Shift As Integer)
          If KeyCode = vbKeyDelete Then
            If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
                         vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                         "Pedido de Exclusão de Preços") = vbYes Then
               MSHFlexGridOrcamento.RemoveItem MSHFlexGridOrcamento.Row
            End If
         End If

End Sub


Private Sub SCalculoTotalNaGrade()
         On Error GoTo ErrorSCalculo

          Dim pContadorLoop As Currency
          Dim xQuantidade As Integer
          Dim xValor As Currency

          LabelTotalEquipamento.Caption = "0,00"
          LabelTotalFrete.Caption = "0,00"
          LabelTotalOrcamento.Caption = "0,00"
          With MSHFlexGridOrcamento
                For pContadorLoop = 1 To .Rows - 1
                    .TextMatrix(pContadorLoop, 6) = Format((IIf(Trim(.TextMatrix(pContadorLoop, 3)) = vbNullString, 0, .TextMatrix(pContadorLoop, 3)) _
                                                 * IIf(Trim(.TextMatrix(pContadorLoop, 4)) = vbNullString, 0, .TextMatrix(pContadorLoop, 4))) _
                                                 - IIf(Trim(.TextMatrix(pContadorLoop, 5)) = vbNullString, 0, .TextMatrix(pContadorLoop, 5)), cMaskCurrency)

                    LabelTotalEquipamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(.TextMatrix(pContadorLoop, 6)), cMaskCurrency)
                     
                Next
          End With

        
           LabelTotalFrete.Caption = Format(IIf(IsNull(TxtValorFrete.Text), 0, CDbl(TxtValorFrete.Text)), cMaskCurrency)

           LabelTotalOrcamento.Caption = Format(CDbl(LabelTotalEquipamento.Caption) + CDbl(LabelTotalFrete.Caption), cMaskCurrency)
           
           
ErrorSCalculo:
           S_EndOFMessage
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        On Error GoTo errSLastLine

        Let CountLine = 0
        aGrade.SetFocus
        For CountLine = 1 To aGrade.Rows - 1
            SendKeys "{DOWN}", True
        Next

errSLastLine:
           S_EndOFMessage
End Sub

Private Function F_BuscaNasGrades(argCodigo As String, ColKey As Integer, argGrid As MSHFlexGrid)
        Dim ColunaAtual As Integer
        Dim pContadorLoop As Integer

        With argGrid
               If .Rows > 1 Then
                  .Col = ColKey
                  Let pContadorLoop = 0
                  For pContadorLoop = 1 To .Rows - 2
                       .Row = pContadorLoop
                       If F_Zero(.Text, 5) = F_Zero(argCodigo, 5) Then F_BuscaNasGrades = .Row: Exit Function
                  Next
                  F_BuscaNasGrades = 0
               End If

               Let .Row = .Rows - 1
        End With
End Function

Private Sub SGradeTitulo()
                With MSHFlexGridOrcamento
                       .Clear: .Rows = 2: .Cols = 9: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1350: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 4620: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimônio": .ColWidth(3) = 1300: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Unid.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignLeftCenter
                       .Col = 5: .Text = "Vr. Venda": .ColWidth(5) = 1150: .ColAlignment(5) = flexAlignRightCenter
                       .Col = 6: .Text = "Qtde": .ColWidth(6) = 650: .ColAlignment(6) = flexAlignRightCenter
                       .Col = 7: .Text = "Valor": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignRightCenter
                       .Col = 8: .Text = "Total": .ColWidth(8) = 1100: .ColAlignment(8) = flexAlignRightCenter
                       .Row = 1: .Col = 2
                   End With

                  S_EndOFMessage
End Sub


Private Function FOrcamento(argString As String) As Boolean
          Dim Flag As Boolean

          Let Flag = True

          Select Case argString
                 Case "Cliente"
                      If Len(Trim(txtCliente.Text)) = 0 Then
                         S_ErroBox "O Cliente não foi informado.", _
                                   "É necessário informar um cliente para o Pedido.", _
                                   "Validação de Campos"
                         Let Flag = False
                      End If
                  Case "Obra"
                      If Len(Trim(txtObra.Text)) = 0 Then
                        S_ErroBox "Não foi informada nenhuma Obra...", _
                                  "É necessário informar uma Obra.", _
                                  "Validação de Campos"
                        Let Flag = False
                      End If
                
          End Select

          If Not Flag Then
             Select Case argString
                    Case "Cliente": txtCliente.SetFocus
                    Case "Obra": txtObra.SetFocus
            End Select
          End If

          FOrcamento = Flag
          S_EndOFMessage
End Function


Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        If Trim(vrtIDOrcamento.Text) = vbNullString Then
           S_ErroBox "Não existe Orçamento carregado no momento.", _
                     "Carregue o Orçamento que deseja Excluir.", _
                     "Exclusão cancelada..."
           GoTo GoSToExclude
        End If

        If MsgBox("Deseja realmente Excluir este Orçamento?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude

         S_Message "Excluindo registro..."
                   With rstOrcamento
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "ID_OrcamentoEquipamentos=" & vrtIDOrcamento.Text
                        If Not .EOF Then
                           !FlagExclusao = True
                           !LoginExclusao = pUsuarioLogado
                           !DataExclusao = Date
                           !HoraExclusao = time
                           .Update
                           .Requery

                           S_Message "Marcando para exclusao todos os itens"
                                  CnnConexao.Execute "Update Eventos_OrcamentosEquipamentosItens " & _
                                                     "Set Eventos_OrcamentosEquipamentosItens.FlagExclusao=False " & _
                                                     "Where Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento=" & vrtIDOrcamento.Text
                                                     
                                   MsgBox "Exclusão concluida com sucesso.", vbExclamation, "Exclusão!"
                                  
                                  SToLoad
                         End If
                    End With

GoSToExclude:
             S_EndOFMessage
             Exit Sub

errGoSToExclude:
   Select Case F_Err(Err.Number, "SToExclude", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToSearch()
       
        With ToolsSensitiveSearchPedidos
             .PassVarWhoForm = Me.Name
             .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptOrcamentosEquipamentos.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

          S_Message "Existe pedido ativo"
                    If Val(LabelCodigo.Caption) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)
                    
                    Set pCrystalSubReport = pCrystalReport.OpenSubreport("EquipamentosItens")
                    For Each pCrystalDatabaseTable In pCrystalSubReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next
                        
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                
                    pCrystalReport.RecordSelectionFormula = "{Eventos_OrcamentosEquipamentos.FlagExclusao}=False " & _
                                                            " and {Eventos_OrcamentosEquipamentos.ID_OrcamentoEquipamentos} = " & vrtIDOrcamento.Text
                    
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.DataBase.Tables
                        pCrystalDatabaseTable.Location = IniPathDataBase
                    Next

           ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
           ToolsIimpression.CRViewerRelatorios.ViewReport
           Set pCrystalReport = Nothing
           Set pCrystalDatabase = Nothing
           Set pCrystalDatabaseTables = Nothing
           Set pCrystalSubReport = Nothing


           S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_MoveRegister(rstOrcamento, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstOrcamento, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstOrcamento, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstOrcamento, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToLoad()
         'On Error GoTo errGoSToLoad

         SToNew

         Rem *** CARREGANDO CABEÇA DO ORÇAMENTO ***
         With rstOrcamento
                If .RecordCount = 0 Then GoTo GoSToLoad

                S_Message "Cabeça do Orcamento..."
                        LabelCodigo.Caption = F_Zero(CStr(!ID_OrcamentoEquipamentos), 5)
                        vrtIDOrcamento.Text = !ID_OrcamentoEquipamentos
                        IDOrcamento = !ID_OrcamentoEquipamentos
                         If Not IsNull(!ID_Vendedor) Then ComboVendedor.id = !ID_Vendedor
                        If Not IsNull(!Cliente) Then txtCliente.Text = !Cliente
                        If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                        If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                        If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                        If Not IsNull(!Obra) Then txtObra.Text = !Obra
                        If Not IsNull(!fone) Then txtFone.Text = !fone
                        If Not IsNull(!AosCuidados) Then TxtAosCuidados.Text = !AosCuidados
                        If Not IsNull(!Faturamento) Then txtFaturamento.Text = !Faturamento
                        If Not IsNull(!Entrega) Then txtEntrega.Text = !Entrega
                        If Not IsNull(!Elaborado) Then vrtElaborado.Text = !Elaborado
                        If Not IsNull(!TotalEquipamento) Then LabelTotalEquipamento.Caption = Format(!TotalEquipamento, cMaskCurrency)
                        If Not IsNull(!TotalOrcamento) Then LabelTotalOrcamento.Caption = Format(!TotalOrcamento, cMaskCurrency)
                        If Not IsNull(!ValorFrete) Then TxtValorFrete.Text = Format(!ValorFrete, cMaskCurrency)
                        If Not IsNull(!Email) Then txtEmail.Text = !Email
                        If Not IsNull(!Observacao) Then txtObservação.Text = !Observacao
                        If Not IsNull(!DataCadastro) Then LabelOrcamento(8).Caption = !DataCadastro
                        vrtStatus.Text = IIf(!FlagAprovado, "APROVADO", "ABERTO")
                        If vrtStatus.Text = "APROVADO" Then
                            vrtStatus.BackColor = vbGreen
                        Else
                            vrtStatus.BackColor = vbRed
                        End If
         End With

         Rem *** CARREGANDO ITENS DO EQUIPAMENTO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SP_ReturnOrcamentoEquipamentosItens"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(vrtIDOrcamento.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 1) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 2) = IIf(IsNull(!Periodo), vbNullString, !Periodo)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 3) = IIf(IsNull(!Quantidade), vbNullString, !Quantidade)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 4) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 5) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                            MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Rows - 1, 6) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            .MoveNext
                            MSHFlexGridOrcamento.AddItem vbNullString
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridOrcamento
        
         SCalculoTotalNaGrade
        
         txtCliente.SetFocus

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

Private Sub SToSave()
        On Error GoTo errGoSToSave
        
        Dim CountDetalhes As Integer
        Dim xContaDetalhe As Integer
        Dim IncluirFatura As String
        Dim TotalReposicao As Double
        
        S_Message "Consistencia dos dados..."
                 If Not FOrcamento("Cliente") Then GoTo GoSToSave
                 If Not FOrcamento("Obra") Then GoTo GoSToSave

        S_Message "Gravando"
                  With rstOrcamento
                       If Trim(vrtIDOrcamento.Text) = vbNullString Then
                          .AddNew
                       Else
                          .Find "ID_OrcamentoEquipamentos=" & vrtIDOrcamento.Text
                          If Not .EOF Then
                             If MsgBox("Orçamento já Cadastrado!" & vbCrLf & _
                                "Deseja realmente ALTERAR ?", _
                                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
                             End If
                           End If

                           Rem *** GRAVANDO CABEÇA DO ORÇAMENTO ***
                           !ID_Empresa = EmpresaID
                           !Cliente = IIf(IsNull(txtCliente.Text), vbNullString, txtCliente.Text)
                           !CNPJ = IIf(IsNull(CNPJ), vbNullString, CNPJ)
                           !IE = IIf(IsNull(IE), vbNullString, IE)
                           !Endereco = IIf(IsNull(txtEndereco.Text), vbNullString, txtEndereco.Text)
                           !Bairro = IIf(IsNull(txtBairro.Text), vbNullString, txtBairro.Text)
                           !Cidade = IIf(IsNull(txtCidade.Text), vbNullString, txtCidade.Text)
                           !Obra = IIf(IsNull(txtObra.Text), vbNullString, txtObra.Text)
                           !Elaborado = pUsuarioLogado
                           !Faturamento = IIf(IsNull(txtFaturamento.Text), vbNullString, txtFaturamento.Text)
                           !Entrega = IIf(IsNull(txtEntrega.Text), vbNullString, txtEntrega.Text)
                           !fone = IIf(IsNull(txtFone.Text), vbNullString, txtFone.Text)
                           !AosCuidados = IIf(IsNull(TxtAosCuidados.Text), vbNullString, TxtAosCuidados.Text)
                           !TotalEquipamento = CDbl(IIf(Trim(LabelTotalEquipamento.Caption) = vbNullString, "0", LabelTotalEquipamento.Caption))
                           !TotalOrcamento = CDbl(IIf(Trim(LabelTotalOrcamento.Caption) = vbNullString, "0", LabelTotalOrcamento.Caption))
                           !ValorFrete = CDbl(IIf(Trim(TxtValorFrete.Text) = vbNullString, "0", TxtValorFrete.Text))
                           !Email = IIf(IsNull(txtEmail.Text), vbNullString, LCase(txtEmail.Text))
                           !Observacao = IIf(IsNull(txtObservação.Text), vbNullString, txtObservação.Text)
                           !ID_Vendedor = ComboVendedor.id
                           If IsNull(!DataCadastro) Then !DataCadastro = Date
                           If IsNull(!FlagAprovado) Then !FlagAprovado = False
                           .Update
                           Let IDOrcamento = !ID_OrcamentoEquipamentos
                           vrtIDOrcamento.Text = !ID_OrcamentoEquipamentos
                       'End If
                     End With

                     Rem *** ITEM DO ORÇAMENTO **************************
                       S_Message "Marcando para exclusao todos os itens"
                                 CnnConexao.Execute "Delete * from Eventos_OrcamentosEquipamentosItens " & _
                                                    "Where Eventos_OrcamentosEquipamentosItens.ID_OrcamentoEquipamento=" & IDOrcamento

                       S_Message "Gravando os detalhes do Pedido"
                                With MSHFlexGridOrcamento
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                               rstOrcamentoEquipamento.AddNew
                                               rstOrcamentoEquipamento!ID_Empresa = EmpresaID
                                               rstOrcamentoEquipamento!ID_OrcamentoEquipamento = IDOrcamento
                                               rstOrcamentoEquipamento!Equipamento = .TextMatrix(CountDetalhes, 1)
                                               rstOrcamentoEquipamento!Periodo = .TextMatrix(CountDetalhes, 2)
                                               rstOrcamentoEquipamento!Quantidade = .TextMatrix(CountDetalhes, 3)
                                               rstOrcamentoEquipamento!ValorUnitario = CDbl(.TextMatrix(CountDetalhes, 4))
                                               rstOrcamentoEquipamento!Desconto = CDbl(IIf(Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString, "0", .TextMatrix(CountDetalhes, 5)))
                                               rstOrcamentoEquipamento!ValorTotal = CDbl(.TextMatrix(CountDetalhes, 6))
                                               If IsNull(rstOrcamentoEquipamento!DataCadastro) Then rstOrcamentoEquipamento!DataCadastro = Date
                                               rstOrcamentoEquipamento.Update
                                            End If
                                        Next
                                 End With
                        Rem ***********************************************
                      
                        MsgBox "Orçamento Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                        SToNew
                        rstOrcamento.MoveLast
                        SToLoad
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

Private Sub SToNew()
       
        On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        txtIDCliente.Text = 0
        TxtValorFrete.Text = 0
        TxtValorFrete.Text = "0,00"
        LabelOrcamento(8).Caption = Date
        LabelCodigo.Caption = "00"
        LabelTotalEquipamento.Caption = "0,00"
        LabelTotalFrete.Caption = "0,00"
        LabelTotalOrcamento.Caption = "0,00"

        SGradeTitulo

        txtCliente.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   Select Case F_Err(Err.Number, "SToNew", Me.Caption)
          Case cErrResumeNext: Resume Next
          Case cErrResume: Resume
          Case cErrExit: Exit Sub
          Case cErrEnd: End
          Case Else
               Resume Next
    End Select
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGridOrcamento_Click()
          With MSHFlexGridOrcamento
                 If .Col = 2 Then
                    ' SCallMeMSHFlexGrid 0
                 Else
                     S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                     'SCorPelaRequisicaoItens
                 End If
          End With
End Sub

Private Sub MSHFlexGridOrcamento_DblClick()
        Dim xExcluir As String

        With MSHFlexGridOrcamento
             .Col = 1
             Let xExcluir = .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             

             If MsgBox(xExcluir & vbCrLf & vbCrLf & "Deseja Realmente EXCLUIR este Equipamento da Grade?" & vbCrLf & vbCrLf, vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento

             S_Message "Excluido da grade..."
                                    
            'remove a linha
            .RemoveItem .Row
            .AddItem vbNullString
                    
             SCalculoTotalNaGrade
        End With

GoMSHFlexGridOrcamento:
                        S_EndOFMessage
End Sub

Private Sub MSHFlexGridOrcamento_KeyPress(KeyAscii As Integer)
       
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim EquipaAnt As String
          Dim EquipamentoLancado As Boolean
          Dim QuantidadeXValor As Currency
          Dim QtdeEquipamento As Double
          Dim Cmd As New ADODB.Command

          With MSHFlexGridOrcamento
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Código
                                        If Trim(.Text) = vbNullString Then
                                           With MSHFlexGridOrcamento
                                                .Col = 1: .SetFocus
                                           End With
                                        Else
                                   
                                           
                                           Set cmdEquipamento.ActiveConnection = CnnConexao
                                               cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
                                           Set rstEquipamento = cmdEquipamento.Execute(, Array(.TextMatrix(.Row, .Col), EmpresaID), adCmdStoredProc)
                                           If rstEquipamento.RecordCount > 0 Then
                                              .TextMatrix(.Row, 0) = rstEquipamento!ID_Produto
                                              .TextMatrix(.Row, 2) = IIf(IsNull(rstEquipamento!Descricao), vbNullString, rstEquipamento!Descricao)
                                              .TextMatrix(.Row, 4) = IIf(IsNull(rstEquipamento!UnidadeMedia), vbNullString, rstEquipamento!UnidadeMedia)
                                              If .TextMatrix(.Row, 6) = vbNullString Then .TextMatrix(.Row, 6) = vbNullString
                                              .Col = 3
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           Else
                                              S_ErroBox "Equipamento não foi localizado", _
                                                        "Verifique se houve o cadastro deste equipamento.", _
                                                        "Validação de Campo..."
                                              .Col = 1:  .SetFocus
                                              .TextMatrix(.Row, 0) = vbNullString
                                              .TextMatrix(.Row, 1) = vbNullString
                                              .TextMatrix(.Row, 2) = vbNullString
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                              Exit Sub
                                           End If
                                           Set rstEquipamento = Nothing
                                           Set cmdEquipamento = Nothing
                                        End If
                                        
                                        EquipamentoLancado = False
                                        Let CelulaAnterior = .Row
                                        EquipaAnt = .TextMatrix(.Row, 1)
                                        For Axcont = 1 To .Rows - 2
                                           .Row = Axcont
                                           .Col = 1
                                           If .Text = EquipaAnt Then
                                                 EquipamentoLancado = True
                                           End If
                                        Next
                                        .Row = CelulaAnterior
                                        .Col = 3
                                        
                                    Case 2 'Descricao
                                           .Col = 3
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 3 'Unidade
                                          .Col = 5
                                    Case 4 'Vr Venda
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           .Col = 5
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                    Case 5 'Quantidade
                                           If Trim(.Text) = vbNullString Then .Text = 1
                                           QtdeEquipamento = .Text
                                           If Trim(.Text) = vbNullString Then
                                              S_ErroBox "Não foi informado a quantidade locada.", _
                                                        "Informe quantidade locada.", _
                                                        "Validações de Campos"
                                              .Col = 5: .SetFocus
                                           Else
                                              .TextMatrix(.Row, 7) = Format(FReturnValorFaixa(.TextMatrix(.Row, 0), IIf(Len(Trim(txtDiasContrato.Text)) = 0, 0, txtDiasContrato.Text)), cMaskCurrency)
                                              .Col = 7
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           End If
                                    
                                    Case 6 'Valor
                                           If Trim(.Text) = "" Then
                                              S_ErroBox "Não foi informado o valor para o Equipamento.", _
                                                        "Informe o valor para este Equipamento.", _
                                                        "Validação de Campos"
                                              Let FlagEquipamentoValor = True
                                              .Col = 7:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            Else
                                               Let FlagEquipamentoValor = False
                                               .Text = Format(.Text, cMaskCurrency)
                                               .TextMatrix(.Row, 9) = Format((IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 7)) = vbNullString, 0, .TextMatrix(.Row, 7))) _
                                                                 - IIf(Trim(.TextMatrix(.Row, 8)) = vbNullString, 0, .TextMatrix(.Row, 8)), cMaskCurrency)
                                               .Col = 8:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                            End If
                                    Case 7 'Total
                                           .TextMatrix(.Row, 7) = Format((IIf(Trim(.TextMatrix(.Row, 5)) = vbNullString, 0, .TextMatrix(.Row, 5)) _
                                                                 * IIf(Trim(.TextMatrix(.Row, 6)) = vbNullString, 0, .TextMatrix(.Row, 6)))
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                           .AddItem vbNullString
                                           If .Row + 1 = .Rows Then
                                              .Row = .Rows - 1
                                           Else
                                              .Row = .Row + 1
                                           End If
                                               
                                           SCalculoTotalNaGrade
                                           SLastLine MSHFlexGridOrcamento
                                           'S_FlexColor RGB(193, 223, 239), RGB(225, 225, 255), MSHFlexGridOrcamento
                                           S_ToMarkActiveCell MSHFlexGridOrcamento.Col, MSHFlexGridOrcamento.Row, MSHFlexGridOrcamento
                                           .Col = 1: .SetFocus
                                   End Select
                           Case vbKeyBack
                                If .Col = 1 Or .Col = 3 Then
                                   If .Col = 1 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Equipamento não pode ser alterado depois do Pedido gravado." & vbCrLf & _
                                                             "Se deseja alterar o Equipamento, exclua-o no pedido lance o que deseja.", _
                                                             "Excluir a linha com o Equipamento.", _
                                                             "Validação de Campo..."
                                                  .Col = 1: .SetFocus
                                                  Exit Sub
                                   End If

                                   If .Col = 3 And MSHFlexGridOrcamento.TextMatrix(MSHFlexGridOrcamento.Row, 14) <> vbNullString Then
                                                   S_ErroBox "O Patrimonio não pode ser  alterado. Se deseja alterar o patrimonio " & vbCrLf & _
                                                             "Exclua do pedido e lance o patrimonio que deseja.", _
                                                             "Excluir a linha com o Patrimonio.", _
                                                             "Validação de Campo..."
                                                  .Col = 3: .SetFocus
                                                  Exit Sub
                                   End If
                                   
                                   If Trim(.Text) <> vbNullString Then
                                      S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridOrcamento
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 1 Or .Col = 3 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 1 Or .Col = 3 Then
                                   .Text = .Text + Chr(KeyAscii)
                                Else
                                   If .Col = 3 Or .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Then
                                      If KeyAscii >= 48 And KeyAscii <= 57 Then .Text = .Text + Chr(KeyAscii)
                                   End If
                                End If
                 End Select
            End With
            'SCorPelaRequisicaoItens

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub


Private Sub TxtAosCuidados_GotFocus()
         With TxtAosCuidados
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtAosCuidados_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtFone.SetFocus
End Sub

Private Sub TxtAosCuidados_LostFocus()
         TxtAosCuidados.BackColor = IniColorLostFocus
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo Pedido..."
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstOrcamento
                If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_OrcamentoEquipamentos=" & txtAutomatico.Text
                   If Not .EOF Then SToLoad
           End With
         End If

        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
         With txtBairro
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidade.SetFocus
End Sub

Private Sub txtBairro_LostFocus()
       txtBairro.BackColor = IniColorLostFocus
End Sub

Private Sub txtCidade_GotFocus()
        With txtCidade
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtCidade_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then TxtAosCuidados.SetFocus
End Sub

Private Sub txtCidade_LostFocus()
         txtCidade.BackColor = IniColorLostFocus
End Sub

Private Sub txtCliente_GotFocus()
        With txtCliente
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEndereco.SetFocus
End Sub

Private Sub txtCliente_LostFocus()
        txtCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtEmail_GotFocus()
        With txtEmail
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtObservação.SetFocus
        Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
        End If
End Sub

Private Sub txtEmail_LostFocus()
        txtEmail.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_GotFocus()
        With txtEndereco
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub TxtEntrega_GotFocus()
        With txtEntrega
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub TxtEntrega_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEmail.SetFocus
End Sub

Private Sub TxtEntrega_LostFocus()
        txtEntrega.BackColor = IniColorLostFocus
End Sub

Private Sub txtFaturamento_GotFocus()
        With txtFaturamento
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtFaturamento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEntrega.SetFocus
End Sub

Private Sub txtFaturamento_LostFocus()
         txtFaturamento.BackColor = IniColorLostFocus
End Sub

Private Sub txtFone_GotFocus()
         With txtFone
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtFone_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtObra.SetFocus
End Sub

Private Sub txtFone_LostFocus()
        txtFone.BackColor = IniColorLostFocus
End Sub

Private Sub txtIDCliente_Change()
        If txtIDCliente.Text <> vbNullString Then
            Dim rstCliente As New ADODB.Recordset
            Dim cmdCliente As New ADODB.Command
         
            Set cmdCliente.ActiveConnection = CnnConexao
                cmdCliente.CommandText = "SP_ReturnClientePorID"
            Set rstCliente = cmdCliente.Execute(, txtIDCliente.Text, adCmdStoredProc)
            With rstCliente
                   If .RecordCount > 0 Then
                       If Not IsNull(!CNPJ) Then CNPJ = !CNPJ
                       If Not IsNull(!InscricaoEstadual) Then IE = !InscricaoEstadual
                       If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                       If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                       If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                       If Not IsNull(!Contato) Then TxtAosCuidados.Text = !Contato
                       If Not IsNull(!Telefone) Then txtFone.Text = !Telefone
                   End If
            End With
            rstCliente.Close
        End If
        
        S_EndOFMessage
End Sub

Private Sub txtObra_GotFocus()
        With txtObra
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ComboVendedor.SetFocus
End Sub

Private Sub txtObra_LostFocus()
        txtObra.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservação_GotFocus()
         With txtObservação
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
         End With
End Sub

Private Sub txtObservação_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyTab Then
                With MSHFlexGridOrcamento
                    .Col = 1: .SetFocus
                End With
         End If
End Sub

Private Sub txtObservação_LostFocus()
         txtObservação.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorFrete_GotFocus()
         With TxtValorFrete
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtValorFrete_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
              If Len(Trim(TxtValorFrete.Text)) > 0 Then TxtValorFrete.Text = Format(TxtValorFrete.Text, cMaskCurrency)
              txtFaturamento.SetFocus
         ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 58 Then
               KeyAscii = 0
         End If
End Sub

Private Sub txtValorFrete_LostFocus()
        TxtValorFrete.BackColor = IniColorLostFocus
        If Len(Trim(TxtValorFrete.Text)) = 0 Then TxtValorFrete.Text = 0
        SCalculoTotalNaGrade
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: SToReport
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                       SToSearch
                    End If
               Case vbKeyF6: SToExclude
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
               Case vbKeyHome: If Shift = 1 Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
        End Select
End Sub
Private Sub Form_Load()
    
        On Error GoTo errGoForm_Load

        S_Message "Acionando Janela de Pedidos..."
                  Let VersaoWin = "V1.0.0.0 - Orçamentos de Equipamentos"
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                  Me.Caption = VersaoWin
                  
                  S_BackColor Me
                  vrtElaborado.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Eventos_OrcamentosEquipamentos") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Eventos_OrcamentosEquipamentosItens") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlOrcamento = "Select * From Eventos_OrcamentosEquipamentos " & _
                                     "Where (((Eventos_OrcamentosEquipamentos.FlagExclusao)=False) and ((Eventos_OrcamentosEquipamentos.ID_Empresa)=" & EmpresaID & ")) " & _
                                     "order by ID_OrcamentoEquipamentos"

                  Let sqlOrcamentoEquipamento = "Select * From Eventos_OrcamentosEquipamentosItens " & _
                                                "Where (((Eventos_OrcamentosEquipamentosItens.FlagExclusao)=False) and ((Eventos_OrcamentosEquipamentosItens.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo o arquivo de Pedidos..."
                  Set rstOrcamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamento.ActiveConnection = CnnConexao
                  rstOrcamento.Open sqlOrcamento, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Pedidos Equipamentos..."
                  Set rstOrcamentoEquipamento = CreateObject("ADODB.RecordSet")
                  Set rstOrcamentoEquipamento.ActiveConnection = CnnConexao
                  rstOrcamentoEquipamento.Open sqlOrcamentoEquipamento, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstOrcamento.AbsolutePosition, rstOrcamento.RecordCount, Me
                  SGradeTitulo
                  
        S_Message "Carregar combos"
                  SCombos
    
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento

                  txtCliente.SetFocus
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
        
        On Error Resume Next
        
        rstOrcamento.Close
        Set rstOrcamento = Nothing
        rstOrcamentoEquipamento.Close
        Set rstOrcamentoEquipamento = Nothing
End Sub


Private Function FReturnValorFaixa(argEquipamento As Integer, argDias As Integer) As Currency
      
        
        Dim rstFaixa As New ADODB.Recordset
        Dim cmdFaixa As New ADODB.Command
        Dim FaixaAnterior As Integer
        
        Set cmdFaixa.ActiveConnection = CnnConexao
            cmdFaixa.CommandText = "SPVendas_ReturnProdutosFaixas"
        Set rstFaixa = cmdFaixa.Execute(, Array(argEquipamento, EmpresaID), adCmdStoredProc)
        With rstFaixa
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                         If argDias = !Faixa Then
                            FReturnValorFaixa = !Valor
                            Exit Function
                         Else
                            FaixaAnterior = !Faixa
                         End If
                         
                         .MoveNext
                Loop
             End If
        End With
        
        FReturnValorFaixa = 0
End Function



