VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasSubstituicaoEquipamentos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Substituição de Equipamentos"
   ClientHeight    =   8565
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   18420
   Icon            =   "Vendas_SubstituicaoEquipamentos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8565
   ScaleWidth      =   18420
   Begin VB.Frame FrameEfetivarSubstituicao 
      Height          =   8535
      Left            =   0
      TabIndex        =   48
      Top             =   8955
      Visible         =   0   'False
      Width           =   18375
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   11
         Left            =   10440
         TabIndex        =   49
         ToolTipText     =   "Sair da Efetivação"
         Top             =   3000
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   1720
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   12
         Left            =   5880
         TabIndex        =   50
         ToolTipText     =   "Confirma Substituição"
         Top             =   3000
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "Efetivar Substituição"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":0E8C
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label labEmpresa 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Efetivar Substituição"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   600
         Index           =   0
         Left            =   6120
         TabIndex        =   52
         Top             =   1080
         Width           =   6045
      End
      Begin VB.Label labOrcamento 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Depois de Efetivada. A Substituição, não pode ser mais alterada"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   960
         Index           =   1
         Left            =   6120
         TabIndex        =   51
         Top             =   6000
         Width           =   6885
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   4680
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":106B
         Top             =   5880
         Width           =   480
      End
   End
   Begin VB.Frame Frame1 
      Height          =   8415
      Index           =   0
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   16815
      Begin VB.Frame Frame2 
         Height          =   2895
         Left            =   13800
         TabIndex        =   36
         Top             =   120
         Width           =   2295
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
            ForeColor       =   &H00404040&
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   38
            ToolTipText     =   "Nome do usuário que esta elaborando o pedido."
            Top             =   2400
            Width           =   2055
         End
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
            ForeColor       =   &H00404040&
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   37
            ToolTipText     =   "Status da Substituição"
            Top             =   1680
            Width           =   2055
         End
         Begin VB.Label LabelData 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Data Atual"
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
            Height          =   195
            Left            =   120
            TabIndex        =   43
            ToolTipText     =   "Data atual do orçamento."
            Top             =   960
            Width           =   2070
         End
         Begin VB.Label LabelCodigo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "00"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   375
            Left            =   120
            TabIndex        =   42
            ToolTipText     =   "Número do Orçamento."
            Top             =   480
            Width           =   2055
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Substituição Nº:"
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
            Index           =   1
            Left            =   120
            TabIndex        =   41
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Elaborado:"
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
            Index           =   13
            Left            =   600
            TabIndex        =   40
            Top             =   2160
            Width           =   1185
         End
         Begin VB.Label LabelOrcamento 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status"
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
            Index           =   9
            Left            =   855
            TabIndex        =   39
            Top             =   1440
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         Height          =   2895
         Index           =   1
         Left            =   600
         TabIndex        =   15
         Top             =   120
         Width           =   13095
         Begin VB.CommandButton cmdSearch 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   0
            Left            =   3120
            TabIndex        =   60
            ToolTipText     =   "Pesquisar Contrato por Patrimônio"
            Top             =   240
            Width           =   375
         End
         Begin VB.TextBox txtSituacao 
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
            ForeColor       =   &H000000FF&
            Height          =   300
            Left            =   11325
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   26
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox txtObservacao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1485
            MaxLength       =   80
            TabIndex        =   25
            ToolTipText     =   "Observação da Substituição"
            Top             =   2040
            Width           =   8655
         End
         Begin VB.TextBox txtObra 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1485
            Locked          =   -1  'True
            TabIndex        =   24
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   1680
            Width           =   8655
         End
         Begin VB.TextBox vrtIDRequisicao 
            BackColor       =   &H000000C0&
            BorderStyle     =   0  'None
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
            Left            =   -360
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   23
            Top             =   0
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtCliente 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1485
            Locked          =   -1  'True
            TabIndex        =   22
            ToolTipText     =   "Nome do usuário que esta elaborando o orçamento."
            Top             =   600
            Width           =   8655
         End
         Begin VB.TextBox txtBairro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1485
            TabIndex        =   21
            Tag             =   "C"
            Top             =   1320
            Width           =   4215
         End
         Begin VB.TextBox txtEndereço 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1485
            TabIndex        =   20
            Tag             =   "C"
            Top             =   960
            Width           =   8655
         End
         Begin VB.TextBox txtCidade 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6780
            TabIndex        =   19
            Tag             =   "C"
            Top             =   1320
            Width           =   3375
         End
         Begin VB.TextBox txtEstado 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   10830
            MaxLength       =   2
            TabIndex        =   18
            Tag             =   "C"
            Top             =   1320
            Width           =   615
         End
         Begin VB.TextBox txtContrato 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   1485
            MaxLength       =   20
            TabIndex        =   17
            ToolTipText     =   "Numero do Contrato"
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox txtSubContrato 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   2685
            MaxLength       =   20
            TabIndex        =   16
            ToolTipText     =   "Versão do Contrato"
            Top             =   240
            Width           =   375
         End
         Begin rdActiveDate.ActiveDate actData 
            Height          =   315
            Left            =   1440
            TabIndex        =   54
            ToolTipText     =   "Data de Lançamento"
            Top             =   2400
            Width           =   1425
            _ExtentX        =   2514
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
         Begin rdActiveDate.ActiveDate ActDataPrevisaoRetirada 
            Height          =   315
            Left            =   5400
            TabIndex        =   56
            ToolTipText     =   "Previsão de Retirada"
            Top             =   2400
            Width           =   1425
            _ExtentX        =   2514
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
         Begin MSMask.MaskEdBox MaskHoraRetirada 
            Height          =   300
            Left            =   9480
            TabIndex        =   58
            ToolTipText     =   "Horario da Retirada"
            Top             =   2400
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   529
            _Version        =   393216
            MaxLength       =   5
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Mask            =   "99:99"
            PromptChar      =   "_"
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Hora Retirada:"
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
            Left            =   7920
            TabIndex        =   57
            Top             =   2400
            Width           =   1425
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Previsão Retirada:"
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
            Left            =   3600
            TabIndex        =   55
            Top             =   2400
            Width           =   1800
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data:"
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
            Left            =   840
            TabIndex        =   53
            Top             =   2400
            Width           =   555
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Situação:"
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
            Left            =   10320
            TabIndex        =   35
            Top             =   240
            Width           =   960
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
            Index           =   5
            Left            =   900
            TabIndex        =   34
            Top             =   2040
            Width           =   540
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
            TabIndex        =   33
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
            Left            =   675
            TabIndex        =   32
            Top             =   600
            Width           =   765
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
            Left            =   435
            TabIndex        =   31
            Top             =   960
            Width           =   1005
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
            Left            =   795
            TabIndex        =   30
            Top             =   1320
            Width           =   645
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
            Left            =   5940
            TabIndex        =   29
            Top             =   1320
            Width           =   750
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "UF:"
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
            Left            =   10380
            TabIndex        =   28
            Top             =   1320
            Width           =   345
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
            Index           =   11
            Left            =   480
            TabIndex        =   27
            Top             =   240
            Width           =   960
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
         Height          =   2175
         Left            =   120
         TabIndex        =   44
         ToolTipText     =   "Grade de Equipamentos.  Informe a quantidade devolvida."
         Top             =   3360
         Width           =   16560
         _ExtentX        =   29210
         _ExtentY        =   3836
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         AllowUserResizing=   1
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
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAcessorios 
         Height          =   2295
         Left            =   120
         TabIndex        =   45
         ToolTipText     =   "Grade de Equipamentos.  Informe a quantidade devolvida."
         Top             =   5880
         Width           =   16575
         _ExtentX        =   29236
         _ExtentY        =   4048
         _Version        =   393216
         FixedCols       =   0
         BackColorFixed  =   8421504
         ForeColorFixed  =   12582912
         BackColorSel    =   16777215
         FocusRect       =   2
         AllowUserResizing=   1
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
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Substituição de Equipamentos"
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
         Left            =   2520
         TabIndex        =   47
         Top             =   3000
         Width           =   11280
      End
      Begin VB.Label LabelOrcamento 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Substituição de Acessórios"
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
         Index           =   8
         Left            =   2280
         TabIndex        =   46
         Top             =   5520
         Width           =   11280
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   16920
      ScaleHeight     =   5655
      ScaleWidth      =   1455
      TabIndex        =   2
      Top             =   0
      Width           =   1455
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   840
         TabIndex        =   3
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1375
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   840
         TabIndex        =   4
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":154D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Recibo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1756
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Pesquisa Pedidos"
         Top             =   2040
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1953
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Efetivar Substituição"
         Top             =   4320
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Efetivar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1B5C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Gravar ou Alterar um  Substituição de Equipamentos"
         Top             =   2760
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Salvar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1D3B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Limpar os campos para uma  nova  Substituição de Equipamentos"
         Top             =   3600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Novo     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":1EC6
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Sair da Substituição de Equipamentos"
         Top             =   5040
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1085
         Caption         =   "Sair           "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":2060
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   11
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":2254
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   12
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":2460
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   10
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "Enviar  Ordem de Serviço. via e-mail."
         Top             =   5640
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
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
         Picture         =   "Vendas_SubstituicaoEquipamentos.frx":263A
         BackColor       =   14215660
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
      Left            =   0
      MaxLength       =   20
      TabIndex        =   1
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtIDSubstituicao 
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
      TabIndex        =   0
      Top             =   3000
      Visible         =   0   'False
      Width           =   975
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   615
      Left            =   16920
      TabIndex        =   59
      Top             =   7800
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1085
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
      Picture         =   "Vendas_SubstituicaoEquipamentos.frx":2F14
      BackColor       =   16761024
      ForeColor       =   16764879
   End
End
Attribute VB_Name = "VendasSubstituicaoEquipamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstSubstituicoes As New ADODB.Recordset
Dim rstSubstituicoesItens As New ADODB.Recordset
Dim rstSubstituicoesAcessorios As New ADODB.Recordset
Dim sqlRequisicao As String
Dim sqlSubstituicoesItens As String
Dim sqlSubstituicoesAcessorios As String
Dim rstPatrimonio As New ADODB.Recordset
Dim cmdPatrimonio As New ADODB.Command
Dim rstAtualizaPatrimonio As New ADODB.Recordset
Dim cmdAtualizaPatrimonio As New ADODB.Command
Dim rstEquipamentosSubstituidos As New ADODB.Recordset
Dim cmdEquipamentosSubstituidos As New ADODB.Command
Dim rstAcessorios As New ADODB.Recordset
Dim CmdAcessorios As New ADODB.Command
Dim IDCliente As Long
Dim IDObra As Long
Dim vrtIDOrcamento As Long
Dim CountLine As Long
Dim CountDetalhes As Integer
Private Sub ExportarSubstituicao()
    On Error GoTo ErrorExport
    
    'Dim Obj As MSXML2.ServerXMLHTTP60
    'Set Obj = New MSXML2.ServerXMLHTTP60
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Dim url, response, Exportar As String
    Dim contentType As String
    Dim resposta As String
    Dim Retorno As Boolean
   

    Exportar = Exportar & LabelCodigo.Caption & ";"
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & IDCliente & ";"
    Exportar = Exportar & IDObra & ";"
    Exportar = Exportar & txtSituacao.Text & ";"
    Exportar = Exportar & ActDataPrevisaoRetirada.Text & ";"
    Exportar = Exportar & ";"
    Exportar = Exportar & ";"
    Exportar = Exportar & ActDataPrevisaoRetirada.Text & ";"
    Exportar = Exportar & txtContrato.Text & ";"
    Exportar = Exportar & txtSubContrato.Text & ";"
    Exportar = Exportar & "0.00; 0.00;0.00; 0.00;0.00;"
    Exportar = Exportar & ActDataPrevisaoRetirada.Text & ";"
    Exportar = Exportar & "0;"
    Exportar = Exportar & ";"
    Exportar = Exportar & txtObservacao.Text & ";"
    Exportar = Exportar & 3
    
    url = UrlMobile & "table=tab_pedido&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&pedido[]="
    url = url & Exportar
    contentType = "text/plain;charset=utf-8"
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta
    S_RegistraLogErros 0, "Exportando Substituição", resposta
        
    Exportar = vbNullString
    
    Dim rstEquipamentosExportar As New ADODB.Recordset
    Dim cmdEquipamentosExportar As New ADODB.Command
         
    Set cmdEquipamentosExportar.ActiveConnection = CnnConexao
        cmdEquipamentosExportar.CommandText = "SPVendas_ReturnSubstituicaoItens"
    Set rstEquipamentosExportar = cmdEquipamentosExportar.Execute(, Array(LabelCodigo.Caption, EmpresaID), adCmdStoredProc)
    With rstEquipamentosExportar
         If .RecordCount > 0 Then
            .MoveLast: .MoveFirst
            Do While Not .EOF
                     If !ID_Equipamento > 0 Then
                            Exportar = Exportar & EmpresaID & ";"
                            Exportar = Exportar & LabelCodigo.Caption & ";"
                            Exportar = Exportar & !Codigo & ";"
                            Exportar = Exportar & !Descricao & ";"
                            Exportar = Exportar & !PATRIMONIO & ";"
                            Exportar = Exportar & ";"
                            Exportar = Exportar & AjustaNum(!quantidade, 2) & ";"
                            Exportar = Exportar & "0.00; 0.00; 0.00;"
                            Exportar = Exportar & IIf(IsNull(!DescricaoAtual), "", !DescricaoAtual) & ";"
                            Exportar = Exportar & IIf(IsNull(!PatrimonioAtual), "", !PatrimonioAtual) & ";"
                            Exportar = Exportar & IIf(IsNull(!QuantidadeSubstituida), "", AjustaNum(!QuantidadeSubstituida, 2))
                       End If
                       .MoveNext
                       If Not .EOF Then Exportar = Exportar & "&pedido_itens[]="
                   Loop
                End If
                .Close
                Set rstEquipamentosExportar = Nothing
                Set cmdEquipamentosExportar = Nothing
    End With
    
    Dim rstAcessoriosExportar As New ADODB.Recordset
    Dim cmdAcessoriosExportar As New ADODB.Command
         
    Set cmdAcessoriosExportar.ActiveConnection = CnnConexao
        cmdAcessoriosExportar.CommandText = "SPVendas_ReturnSubstituicaoAcessorios"
    Set rstAcessoriosExportar = cmdAcessoriosExportar.Execute(, Array(LabelCodigo.Caption, EmpresaID), adCmdStoredProc)
    With rstAcessoriosExportar
              If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                 Exportar = Exportar & "&pedido_itens[]="
                 Do While Not .EOF
                          If Not IsNull(!ID_Acessorio) Then
                                Exportar = Exportar & EmpresaID & ";"
                                Exportar = Exportar & LabelCodigo.Caption & ";"
                                Exportar = Exportar & !Codigo & ";"
                                Exportar = Exportar & !Descricao & ";"
                                Exportar = Exportar & ";"
                                Exportar = Exportar & AjustaNum(!quantidade, 2) & ";"
                                Exportar = Exportar & "0.00; 0.00; 0.00;"
                                Exportar = Exportar & IIf(IsNull(!DescricaoSubstituido), vbNullString, !DescricaoSubstituido) & ";"
                                Exportar = Exportar & IIf(IsNull(!CodigoSubstituido), vbNullString, !CodigoSubstituido) & ";"
                                Exportar = Exportar & IIf(IsNull(!QuantidadeSubstituida), vbNullString, AjustaNum(!QuantidadeSubstituida, 2))
                           End If
                           .MoveNext
                           If Not .EOF Then Exportar = Exportar & "&pedido_itens[]="
                 Loop
              End If
              .Close
              Set rstAcessoriosExportar = Nothing
              Set cmdAcessoriosExportar = Nothing
    End With
    url = UrlMobile & "table=tab_pedido_itens&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&pedido_itens[]="
    url = url & Exportar
    contentType = "text/plain;charset=utf-8"
    Set Obj = New MSXML2.XMLHTTP60
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta
    S_RegistraLogErros 0, "Exportando Pedido", resposta

ErrorExport:
     S_EndOFMessage
End Sub

Private Sub SDadosContrato()
        If txtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosContrato As New ADODB.Recordset
         Dim cmdDadosContrato As New ADODB.Command
         
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                SGradeTitulo
                If .RecordCount > 0 Then
                
                    vrtIDOrcamento = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                    txtSituacao.Text = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                    txtCliente.Text = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                    txtEndereço.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtBairro.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    txtCidade.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstado.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtObra.Text = IIf(IsNull(!Obra), vbNullString, !Obra)
                    IDCliente = !ID_Cliente
                    IDObra = !ID_Obra
                Else
                     S_ErroBox "Contrato não encontrado.", _
                               "Informe numero de contrato existente.", _
                               "Consistência de Dados"
                      Exit Sub
                
                End If
         End With
         S_EndOFMessage
End Sub

Private Sub SEquipamentosContrato()
 
         If txtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         'CnnConexao.Execute "Delete * from Temp_RelatorioTroca"
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
         Set rstEquipamentos = cmdEquipamentos.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                "Informe numero de contrato aberto.", _
                                "Consistência de Dados"
                       Exit Sub
                   End If
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) Then
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade - !QuantidadeDevolvida)
                                    MSHFlexGrid.AddItem vbNullString
                                    
                                    'carrega arquivo Temp_RelatorioTroca
'                                     CnnConexao.Execute "Insert into Temp_RelatorioTroca (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
'                                                    "Values " & _
'                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !Codigo & "', '" & !Descricao & "', '" & !UnidadeMedida & "', " & !Quantidade & ")"
                                    
                                    
                                    
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid

         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim CmdAcessorios As New ADODB.Command
         
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContrato"
         Set rstAcessorios = CmdAcessorios.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                "Informe numero de contrato aberto.", _
                                "Consistência de Dados"
                       Exit Sub
                   End If
                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) Then
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                                    MSHFlexGridAcessorios.AddItem vbNullString
                                      'carrega arquivo Temp_RelatorioTroca
'                                     CnnConexao.Execute "Insert into Temp_RelatorioTroca (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
'                                                    "Values " & _
'                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !Codigo & "', '" & !Descricao & "', '" & !Unidade & "', " & !Quantidade & ")"
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstSubstituicoes
               .Requery
                If .RecordCount > 0 Then
                    Select Case IniRegisterPositioning
                           Case Is = 0
                                If .RecordCount > 0 Then .MoveLast: .MoveFirst
                                SToLoad txtIDSubstituicao.Text
                           Case Is = 1
                                If .RecordCount > 0 Then .MoveFirst: .MoveLast
                                SToLoad txtIDSubstituicao.Text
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

          Let Busca = InputBox("Informe o número da Substituição que deseja localizar.", "Busca pelo Número da Substituição.")
          If Trim(Busca) <> vbNullString And IsNumeric(Busca) Then
              With rstSubstituicoes
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "ID_Substituicao =" & Busca
                     If Not .EOF Then
                        SToLoad CDbl(Busca)
                     Else
                         S_ErroBox "Nenhuma Substituição foi encontrada com o número pedido.", _
                                   "Refaça a busca ou chame relatórios e verique se existe a Substituição que procura.", _
                                   "Busca sem sucesso..."
                     End If
              End With
         Else
             S_ErroBox "Informação inadequada.", _
                       "O que foi informado não é número de orçamento.", _
                       "Busca cancelada..."
         End If

        S_EndOFMessage
End Sub

Private Sub actData_GotFocus()
        With actData
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActDataPrevisaoRetirada.SetFocus
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub


Private Sub ActDataPrevisaoRetirada_GotFocus()
        With ActDataPrevisaoRetirada
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActDataPrevisaoRetirada_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then MaskHoraRetirada.SetFocus
End Sub

Private Sub ActDataPrevisaoRetirada_LostFocus()
         ActDataPrevisaoRetirada.BackColor = IniColorLostFocus
End Sub


Private Sub cmdSearch_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Patrimonio"
            .Show
        End With
End Sub

Private Sub MaskHoraRetirada_GotFocus()
        With MaskHoraRetirada
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MaskHoraRetirada_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            With MSHFlexGrid
                 .Row = 1: .Col = 1: .SetFocus
            End With
        End If
End Sub

Private Sub MaskHoraRetirada_LostFocus()
       MaskHoraRetirada.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 12: StoEfetivar
               Case 11: FrameEfetivarSubstituicao.Visible = False
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
               Case 6
                     If txtIDSubstituicao.Text = "" Then
                            S_ErroBox "Salve a Substituição primeiro e depois clique em Efetivar para confirmar a substituição.", "Salve a Substituição", "Verificação de Dados..."
                            Exit Sub
                     End If
'                     If vrtStatus.Text = "EFETIVADA" Then
'                         S_ErroBox "Esta Substituição já foi Efetivada.", "Faça uma nova substituição ", "Verificação de Dados..."
'                         Exit Sub
'                     End If
                     FrameEfetivarSubstituicao.Visible = True: FrameEfetivarSubstituicao.Top = 0
               Case 5: SToSearch
               Case 4: STermoSubstituicao
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
        

End Sub

Private Sub MSHFlexGrid_Click()
        With MSHFlexGrid
             If Len(Trim(.TextMatrix(.Row, 5))) = 0 Then .TextMatrix(.Row, 5) = Date
        End With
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

Private Sub SGradeTitulo()
        S_Message "Cria o cabecalho..."
                  With MSHFlexGrid
                       .Clear: .Rows = 2: .Cols = 14: .Row = 0
                       .Col = 0: .ColWidth(0) = 0
                       .Col = 1: .Text = "Código": .ColWidth(1) = 1300: .ColAlignment(1) = flexAlignLeftCenter
                       .Col = 2: .Text = "Descrição": .ColWidth(2) = 3800: .ColAlignment(2) = flexAlignLeftCenter
                       .Col = 3: .Text = "Patrimonio": .ColWidth(3) = 1370: .ColAlignment(3) = flexAlignLeftCenter
                       .Col = 4: .Text = "Qtde.": .ColWidth(4) = 600: .ColAlignment(4) = flexAlignRightCenter
                       .Col = 5: .Text = "Data": .ColWidth(5) = 1200: .ColAlignment(5) = flexAlignLeftCenter
                       .Col = 6: .Text = "Patr. Atual": .ColWidth(6) = 1350: .ColAlignment(6) = flexAlignLeftCenter
                       .Col = 7: .Text = "Descrição": .ColWidth(7) = 3550: .ColAlignment(7) = flexAlignLeftCenter
                       .Col = 8: .Text = "Qtde. Subs.": .ColWidth(8) = 1300: .ColAlignment(8) = flexAlignLeftCenter
                       .Col = 9: .Text = "SubLocação": .ColWidth(9) = 2020: .ColAlignment(9) = flexAlignLeftCenter
                       .Col = 10:  .Text = vbNullString: .ColWidth(10) = 0
                       .Col = 11: .Text = vbNullString: .ColWidth(11) = 0
                       .Col = 12: .Text = vbNullString: .ColWidth(12) = 0
                       .Col = 13: .Text = vbNullString: .ColWidth(13) = 0
                       .Row = 1: .Col = 2
                   End With
                   
                    With MSHFlexGridAcessorios
                        .Clear: .Rows = 2: .Cols = 10: .Row = 0
                        .Col = 0: .ColWidth(0) = 0
                        .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignRightCenter
                        .Col = 2: .Text = "Descrição": .ColWidth(2) = 4720: .ColAlignment(2) = flexAlignLeftCenter
                        .Col = 3: .Text = "Unid.": .ColWidth(3) = 700: .ColAlignment(3) = flexAlignLeftCenter
                        .Col = 4: .Text = "Qtde": .ColWidth(4) = 720: .ColAlignment(4) = flexAlignRightBottom
                        .Col = 5: .Text = "Aces. Atual": .ColWidth(5) = 1420: .ColAlignment(5) = flexAlignRightBottom
                        .Col = 6: .Text = "Descrição": .ColWidth(6) = 4700: .ColAlignment(6) = flexAlignLeftCenter
                        .Col = 7: .Text = "Data": .ColWidth(7) = 1250: .ColAlignment(7) = flexAlignRightBottom
                        .Col = 8: .Text = "Qtde. Subst.": .ColWidth(8) = 1500: .ColAlignment(8) = flexAlignRightBottom
                        .Col = 9:  .Text = vbNullString: .ColWidth(9) = 0
                        .Row = 1: .Col = 2
                    End With
                   S_EndOFMessage
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Vendas_Substituicao|ID_Substituicao/Contrato/DataCadastro/Nome|ID_Substituicao/Contrato/DataCadastro/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoSql = "SP_ReturnSubstituicao"
             .Show
        End With
        
        S_EndOFMessage
End Sub
Private Sub STermoSubstituicao()
       If Len(Trim(txtIDSubstituicao.Text)) = 0 Then
            S_ErroBox "Para imprimir o termo de Substituição grave o orçamento primeiro.", _
                      "Orçamento de Substituição não informado.", _
                      "Validação de Campo..."
            Exit Sub
        End If
        
        On Error GoTo ErrorReport
        SCarregarEquipamentosSubstituidos
        SCarregarEquipamentosObra
         
         
       If rstSubstituicoes.RecordCount > 0 Then rstSubstituicoes.MoveFirst
          rstSubstituicoes.Find "ID_Substituicao = " & txtIDSubstituicao.Text
       If Not rstSubstituicoes.EOF Then
                        Dim CountTable As Long

                        S_Message "Carregando View do Relatório..."
                        Set pCrystalReport = pCrystalApplication.OpenReport(IniPathStructureReport & "rptTermoTrocaEquipamento.rpt")

                        Set pCrystalDatabase = pCrystalReport.Database
                        Set pCrystalDatabaseTables = pCrystalDatabase.Tables

                        S_Message "Parametros redefinidos pelo sistema..."
                        S_ImpPreview

                        S_Message "Verificando localização da base de dados..."
                        For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
                            pCrystalDatabaseTable.Location = IniPathDataBase
                        Next
                        pCrystalReport.RecordSelectionFormula = "{Vendas_Substituicao.FlagExclusao}=False " & _
                                                                " and {Vendas_Substituicao.ID_Substituicao} = " & txtIDSubstituicao.Text
                       
                        ToolsIimpression.CRViewerRelatorios.Refresh
                        ToolsIimpression.CRViewerRelatorios.ReportSource = pCrystalReport
                        ToolsIimpression.CRViewerRelatorios.ViewReport
                        
                        Set pCrystalReport = Nothing
                        Set pCrystalDatabase = Nothing
                        Set pCrystalDatabaseTables = Nothing
                        Set pCrystalSubReport = Nothing

      Else
                        S_ErroBox "Nada foi encontrado...", "Nenhum registro que satisfaça pela condição informada.", "Busca sem sucesso..."
      End If
      S_EndOFMessage

ErrorReport:
      S_EndOFMessage
End Sub

Private Sub SToReport()
          Dim WhatReport As String
          On Error Resume Next
          
          SCarregarEquipamentosSubstituidos
         'SCarregarEquipamentosObra

          S_Message "Verificando existencia da estrutura do relatório"
                    WhatReport = IniPathStructureReport & "rptTermoTrocaEquipamento.rpt"
                    If Dir(WhatReport) = vbNullString Then
                       S_ErroBox "Não foi localizado o arquivo de Estrutura do relatório no caminho: " & IniPathStructureReport, _
                                 "Vá a configuração do seu sistema na Aba Caminhos, informe quem que pasta estão os relatórios.", _
                                 "Validação de relatório"
                       S_EndOFMessage
                       Exit Sub
                    End If

          S_Message "Existe pedido ativo"
                    If Val(vrtIDRequisicao.Text) = 0 Then
                        S_ErroBox "Nenhum pedido foi escolhido para impressão.", _
                                  "Escolha um pedido para iniciar a impressão.", _
                                  "Validação para impressão."
                                   Exit Sub
                    End If

          S_Message "Procura o  Relatório..."
                    Set pCrystalReport = pCrystalApplication.OpenReport(WhatReport)

          S_Message "Parametros redefinidos pelo sistema..."
                    S_ImpPreview

          S_Message "Carregando View do Relatório..."
                    pCrystalReport.RecordSelectionFormula = "{Vendas_Substituicao.ID_Requisicao}=" & vrtIDRequisicao.Text & _
                                                            " and {Vendas_Substituicao.FlagExclusao}=False"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterMarketing").Text = "'" & IniReportParameterMarketing & "'"
                    pCrystalReport.FormulaFields.GetItemByName("ParameterObservation").Text = "'" & IniReportParameterObservation & "'"
                    pCrystalReport.FormulaFields.GetItemByName("FlagZebrar").Text = IIf(IniReportEffectDisplayZebrarDetails, "'True'", "'False'")
                    
          S_Message "Localizando base de dados para relatório..."
                    For Each pCrystalDatabaseTable In pCrystalReport.Database.Tables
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
Private Sub SCarregarEquipamentosObra()
         CnnConexao.Execute "Delete * from Temp_RelatorioTroca"
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         Set cmdEquipamentos.ActiveConnection = CnnConexao
             cmdEquipamentos.CommandText = "SPVendas_ReturnSubstituicaoItens"
         Set rstEquipamentos = cmdEquipamentos.Execute(, Array(txtIDSubstituicao.Text, EmpresaID), adCmdStoredProc)
         With rstEquipamentos
                If .RecordCount > 0 Then
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) Then
                                    'carrega arquivo Temp_RelatorioTroca
                                     CnnConexao.Execute "Insert into Temp_RelatorioTroca (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !PatrimonioAtual & "', '" & !DescricaoAtual & "', '" & !PatrimonioAtual & "', '" & !Unidade & "', " & !QuantidadeSubstituida & ")"
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
       
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnSubstituicaoAcessorios"
         Set rstAcessorios = CmdAcessorios.Execute(, Array(txtIDSubstituicao.Text, EmpresaID), adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst

                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) Then
                                      'carrega arquivo Temp_RelatorioTroca
                                     CnnConexao.Execute "Insert into Temp_RelatorioTroca (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !CodigoSubstituido & "', '" & !DescricaoSubstituido & "', '" & !Unidade & "', " & !QuantidadeSubstituida & ")"
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With

End Sub

Private Sub SCarregarEquipamentosSubstituidos()
         CnnConexao.Execute "Delete * from Temp_Relatorio"
         
         
         
        Set cmdEquipamentosSubstituidos.ActiveConnection = CnnConexao
            cmdEquipamentosSubstituidos.CommandText = "SPVendas_ReturnSubstituicaoItens"
        Set rstEquipamentosSubstituidos = cmdEquipamentosSubstituidos.Execute(, Array(txtIDSubstituicao.Text, EmpresaID), adCmdStoredProc)
        With rstEquipamentosSubstituidos
             If .RecordCount > 0 Then
                 .MoveLast: .MoveFirst
                   
                 Do While Not .EOF
                          If Not IsNull(!ID_Equipamento) Then
                                    'carrega arquivo Temp_Relatorio
                                    SqlView = "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Patrimonio, Unidade, Quantidade) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !PATRIMONIO & "', '" & !Descricao & "', '" & !PATRIMONIO & "', '" & !Unidade & "', " & !QuantidadeSubstituida & ")"
                                     CnnConexao.Execute SqlView
                                                    
                                                    
                          End If
                         .MoveNext
                   Loop
               End If
         End With
         
         Dim rstAcessoriosSubstituido As New ADODB.Recordset
         Dim CmdAcessoriosSubstituido As New ADODB.Command
         
         Set CmdAcessoriosSubstituido.ActiveConnection = CnnConexao
            CmdAcessoriosSubstituido.CommandText = "SPVendas_ReturnSubstituicaoAcessorios"
         Set rstAcessoriosSubstituido = CmdAcessoriosSubstituido.Execute(, Array(txtIDSubstituicao.Text, EmpresaID), adCmdStoredProc)
         With rstAcessoriosSubstituido
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                Do While Not .EOF
                        If Not IsNull(!ID_Acessorio) Then
                                      'carrega arquivo Temp_RelatorioTroca
                                     CnnConexao.Execute "Insert into Temp_RelatorioTroca (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !CodigoSubstituido & "', '" & !DescricaoSubstituido & "', '" & !Unidade & "', " & !QuantidadeSubstituida & ")"
                                                    
                                     CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
                                                    "Values " & _
                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !Codigo & "', '" & !Descricao & "', '" & !Unidade & "', " & !QuantidadeSubstituida & ")"
                         End If
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstAcessoriosSubstituido = Nothing
                Set CmdAcessoriosSubstituido = Nothing
        End With
End Sub
Private Sub SToLastRegister()
        If F_MoveRegister(rstSubstituicoes, MOVE_LAST, Me) Then SToLoad rstSubstituicoes!ID_Substituicao
End Sub

Private Sub SToNextRegister()
        If F_MoveRegister(rstSubstituicoes, MOVE_NEXT, Me) Then SToLoad rstSubstituicoes!ID_Substituicao
End Sub

Private Sub SToPreviousRegister()
       If F_MoveRegister(rstSubstituicoes, MOVE_PREVIOUS, Me) Then SToLoad rstSubstituicoes!ID_Substituicao
End Sub

Private Sub SToFirstRegister()
        If F_MoveRegister(rstSubstituicoes, MOVE_FIRST, Me) Then SToLoad rstSubstituicoes!ID_Substituicao
End Sub

Private Sub SToLoad(argID As Long)
    
        On Error GoTo errGoSToLoad
        
        SToNew
        With rstSubstituicoes
                txtIDSubstituicao.Text = rstSubstituicoes!ID_Substituicao
                LabelCodigo.Caption = F_Zero(CStr(rstSubstituicoes!ID_Substituicao), 5)
                txtContrato.Text = IIf(IsNull(!Contrato), Null, !Contrato)
                txtSubContrato.Text = IIf(IsNull(!subcontrato), Null, !subcontrato)
                If Not IsNull(!data) Then actData.Text = !data
                If Not IsNull(!DataPrevisao) Then ActDataPrevisaoRetirada.Text = !DataPrevisao
                If Not IsNull(!HoraRetirada) Then MaskHoraRetirada.Text = !HoraRetirada
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                LabelData.Caption = IIf(IsNull(!DataCadastro), Null, !DataCadastro)
                vrtElaborado.Text = IIf(IsNull(!Elaborado), Null, !Elaborado)
                vrtStatus.Text = IIf(!FlagSubstituicaoEfetivada, "EFETIVADA", "NÃO EFETIVADA")
        End With
        
        CnnConexao.Execute "Delete * from Temp_Relatorio"
        
        SDadosContrato
        
        
        Rem *** CARREGANDO ITENS DA SUBSTITUIÇÃO ***
        Dim rstEquipamentos As New ADODB.Recordset
        Dim cmdEquipamentos As New ADODB.Command
         
        Set cmdEquipamentos.ActiveConnection = CnnConexao
            cmdEquipamentos.CommandText = "SPVendas_ReturnSubstituicaoItens"
        Set rstEquipamentos = cmdEquipamentos.Execute(, Array(argID, EmpresaID), adCmdStoredProc)
        With rstEquipamentos
             SGradeTitulo
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                   
                Do While Not .EOF
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Equipamento
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), 0, !quantidade)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = IIf(IsNull(!DataSubstituicao), vbNullString, !DataSubstituicao)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = IIf(IsNull(!PatrimonioAtual), vbNullString, !PatrimonioAtual)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = IIf(IsNull(!DescricaoAtual), vbNullString, !DescricaoAtual)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = IIf(IsNull(!QuantidadeSubstituida), vbNullString, !QuantidadeSubstituida)
                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 9) = IIf(IsNull(!SubLocacao), vbNullString, !SubLocacao)
                         MSHFlexGrid.AddItem vbNullString
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
        End With
        S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
        Rem *******************************************

   Rem *** CARREGANDO ACESSORIOS DA SUBSTITUIÇÃO ***
        Dim rstAcessorios As New ADODB.Recordset
        Dim CmdAcessorios As New ADODB.Command
         
        Set CmdAcessorios.ActiveConnection = CnnConexao
            CmdAcessorios.CommandText = "SPVendas_ReturnSubstituicaoAcessorios"
        Set rstAcessorios = CmdAcessorios.Execute(, Array(argID, EmpresaID), adCmdStoredProc)
        With rstAcessorios
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                   
                Do While Not .EOF
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Acessorio
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 4) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 5) = IIf(IsNull(!CodigoSubstituido), vbNullString, !CodigoSubstituido)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 6) = IIf(IsNull(!DescricaoSubstituido), vbNullString, !DescricaoSubstituido)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 7) = IIf(IsNull(!DataSubstituicao), vbNullString, !DataSubstituicao)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 8) = IIf(IsNull(!QuantidadeSubstituida), vbNullString, !QuantidadeSubstituida)
                         MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 9) = IIf(IsNull(!ID_AcessorioSubstituido), vbNullString, !ID_AcessorioSubstituido)
                         MSHFlexGridAcessorios.AddItem vbNullString
                         
'                         If Not IsNull(!ID_Acessorio) Then
'                                      'carrega arquivo Temp_RelatorioTroca
'                                     CnnConexao.Execute "Insert into Temp_Relatorio (ID_Empresa, ID_Orcamento, Codigo, Descricao, Unidade, Quantidade) " & _
'                                                    "Values " & _
'                                                    "(" & EmpresaID & ", " & txtIDSubstituicao.Text & ", '" & !Codigo & "', '" & !Descricao & "', '" & !Unidade & "', " & !Quantidade & ")"
'                         End If
                         
                         .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
        End With
        S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGrid
        MSHFlexGrid.Row = 1
        MSHFlexGrid.Col = 5
        MSHFlexGrid.SetFocus

GoSToLoad:
         S_EndOFMessage
         Exit Sub

errGoSToLoad:
   
    S_EndOFMessage
End Sub
Private Sub StoEfetivar()

On Error GoTo ErrEfetivar

            If vrtStatus.Text = "EFETIVADA" Then
                     S_ErroBox "Esta Substituição já foi Efetivada.", "Faça uma nova substituição ", "Verificação de Dados..."
                     Exit Sub
            End If
            If txtIDSubstituicao.Text = "" Then
                     S_ErroBox "Salve a Substituição primeiro e depois clique em Efetivar para confirmar a substituição.", "Salve a Substituição", "Verificação de Dados..."
                     Exit Sub
            End If
            
            
            CnnConexao.Execute "Update Vendas_Substituicao set FlagSubstituicaoEfetivada = 1 " & _
                               "Where ID_Substituicao = " & txtIDSubstituicao.Text
           'efetivando a Substituição
            For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
                            'atualiza o Cliente no Patrimonio, se for informado o Patrimonio
                            If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                                    Dim AxContrato As String
                                    
                                   'Verifica se o Patrimonio existe
                                    Set cmdPatrimonio.ActiveConnection = CnnConexao
                                         cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioSubstituicao"
                                    Set rstPatrimonio = cmdPatrimonio.Execute(, MSHFlexGrid.TextMatrix(CountDetalhes, 6), adCmdStoredProc)
                                    If rstPatrimonio.RecordCount > 0 Then
                                         If rstPatrimonio!ID_Cliente > 0 And Not rstPatrimonio!FlagControlarEstoque Then
                                             S_ErroBox "Este Patrimonio está locado no cliente '" & vbCrLf & rstPatrimonio!Cliente & "'", _
                                                       "Equipamento está locado.", _
                                                       "Validação de Campo..."
                                             Exit Sub
                                         End If
                                    End If
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 7) = rstPatrimonio!DescricaoResumida
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 10) = rstPatrimonio!ID_Produto
                                    MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 11) = rstPatrimonio!Codigo
                                    If EmpresaCNPJ = "21.182.022/0001-90" Then
                                            If MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 7) <> "" Then
                                               MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 7) = MSHFlexGrid.TextMatrix(MSHFlexGrid.Row, 7) & " " & IIf(IsNull(rstPatrimonio!NotaFiscal), vbNullString, rstPatrimonio!NotaFiscal) & " " & IIf(IsNull(rstPatrimonio!Situacao), vbNullString, rstPatrimonio!Situacao)
                                            End If
                                    End If
                                    'Apenas Substituição
                                    If CDbl(MSHFlexGrid.TextMatrix(CountDetalhes, 4)) = CDbl(MSHFlexGrid.TextMatrix(CountDetalhes, 8)) Then
                                                
                                                'If Not rstPatrimonio!FlagControlarEstoque Then
'                                                    Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
'                                                        cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
'                                                    Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(MSHFlexGrid.TextMatrix(CountDetalhes, 0), MSHFlexGrid.TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
'                                                    If rstAtualizaPatrimonio.RecordCount > 0 Then
                                                           AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
'                                                            CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set " & _
'                                                                               " ID_Cliente = " & IDCliente & ", " & _
'                                                                               " ID_Obra = " & IDObra & ", " & _
'                                                                               " ID_Pedido = " & vrtIDOrcamento & ", " & _
'                                                                               " Contrato = '" & AxContrato & "' " & _
'                                                                               " Where Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & "'"
'                                                                               '" Where ID_Produto = " & rstPatrimonio!ID_Produto & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & "'"
'                                                                               '" Where ID_Produto = " & MSHFlexGrid.TextMatrix(CountDetalhes, 10) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & "'"
'
'                                                         'libera o patrimonio anterior
'                                                         SqlView = "Update Vendas_CadastroProdutosPatrimonio set " & _
'                                                                           " ID_Cliente = 0, " & _
'                                                                           " ID_Pedido = 0, " & _
'                                                                           " ID_Obra = 0, " & _
'                                                                           " Contrato = Null " & _
'                                                                           " Where Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
'                                                         CnnConexao.Execute SqlView
'                                                    End If

                                                     Dim cmdAtualizaPatrimonio As New ADODB.Command
                                                     Dim parAtualizaPatrimonio As New ADODB.Parameter
                                                    'atualiza Patrimonio pela procedure
                                                     With cmdAtualizaPatrimonio
                                                            Set .ActiveConnection = CnnConexao
                                                                .CommandText = "SPUpdate_PatrimonioSubstituido"
                                                                .CommandType = adCmdStoredProc
                                                            Set parAtualizaPatrimonio = .CreateParameter("parPatrimonioAtual", adChar, , 50, MSHFlexGrid.TextMatrix(CountDetalhes, 6)): .Parameters.Append parAtualizaPatrimonio
                                                            Set parAtualizaPatrimonio = .CreateParameter("parIDCliente", adInteger, , , IDCliente): .Parameters.Append parAtualizaPatrimonio
                                                            Set parAtualizaPatrimonio = .CreateParameter("parIDObra", adInteger, , , IDObra): .Parameters.Append parAtualizaPatrimonio
                                                            Set parAtualizaPatrimonio = .CreateParameter("parIDPedido", adInteger, , , vrtIDOrcamento): .Parameters.Append parAtualizaPatrimonio
                                                            Set parAtualizaPatrimonio = .CreateParameter("parContrato", adChar, , 50, AxContrato): .Parameters.Append parAtualizaPatrimonio
                                                            .Execute
                                                     End With
                                                     Set cmdAtualizaPatrimonio = Nothing
                                                     Set parAtualizaPatrimonio = Nothing
                                                      
                                                     Dim cmdAtualizaPatrimonioAnterior As New ADODB.Command
                                                     Dim parAtualizaPatrimonioAnterior As New ADODB.Parameter
                                                     'Libera o Patrimonio pela procedure
                                                     With cmdAtualizaPatrimonioAnterior
                                                            Set .ActiveConnection = CnnConexao
                                                                .CommandText = "SPUpdate_PatrimonioSubstituido"
                                                                .CommandType = adCmdStoredProc
                                                            Set parAtualizaPatrimonioAnterior = .CreateParameter("parPatrimonioAtual", adChar, , 50, MSHFlexGrid.TextMatrix(CountDetalhes, 3)): .Parameters.Append parAtualizaPatrimonioAnterior
                                                            Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDCliente", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                                            Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDObra", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                                            Set parAtualizaPatrimonioAnterior = .CreateParameter("parIDPedido", adInteger, , , 0): .Parameters.Append parAtualizaPatrimonioAnterior
                                                            Set parAtualizaPatrimonioAnterior = .CreateParameter("parContrato", adChar, , 50, ""): .Parameters.Append parAtualizaPatrimonioAnterior
                                                            .Execute
                                                     End With
                                                     Set cmdAtualizaPatrimonioAnterior = Nothing
                                                     Set parAtualizaPatrimonioAnterior = Nothing
                                                    
                                                 
                                                    'atualiza o Patrimonio no Orçamento
                                                    CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set " & _
                                                                   "   Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 6) & "'" & _
                                                                   " , ID_Equipamento = " & rstPatrimonio!ID_Produto & _
                                                                   " , Codigo = '" & rstPatrimonio!Codigo & "'" & _
                                                                   " , Descricao = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & "'" & _
                                                                   " , Preco = " & Replace(Replace(rstPatrimonio!ValorVenda, ".", ""), ",", ".") & _
                                                                   " Where Vendas_OrcamentosEquipamento.ID_Orcamento = " & vrtIDOrcamento & " and ID_Equipamento =  " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
                                    Else
                                               'Altera a Quantidade
                                               CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set Quantidade = " & CDbl(MSHFlexGrid.TextMatrix(CountDetalhes, 4)) - CDbl(MSHFlexGrid.TextMatrix(CountDetalhes, 8)) & _
                                                                  " Where Vendas_OrcamentosEquipamento.ID_Orcamento = " & vrtIDOrcamento & " and ID_Equipamento =  " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
                                     
                                               'Retorna os dados do equipamento ID, Codigo, Descricao
                                               Dim rstRetornaDadosPatrimonio As New ADODB.Recordset
                                               Dim cmdRetornaDadosPatrimonio As New ADODB.Command
                                               Dim PatrimonioSubstituto As String
                                               Dim IDPatrimonioSubstituto As Long
                                               Dim CodigoEquipamentoSubstituto As String
                                               Dim CodigoPatrimonioSubstituto As String
                                               Dim DescricaoEquipamentoSubstituto As String
                                               Dim ValorPatrimonioSubstituto As Double
                                               
                                                PatrimonioSubstituto = MSHFlexGrid.TextMatrix(CountDetalhes, 6)
                                               
                                              
                                               Set cmdRetornaDadosPatrimonio.ActiveConnection = CnnConexao
                                                   cmdRetornaDadosPatrimonio.CommandText = "SPVendas_ReturnDadosPatrimonio"
                                               Set rstRetornaDadosPatrimonio = cmdRetornaDadosPatrimonio.Execute(, PatrimonioSubstituto, adCmdStoredProc)
                                               If rstRetornaDadosPatrimonio.RecordCount > 0 Then
                                                   If Not IsNull(rstRetornaDadosPatrimonio!ID_Produto) Then IDPatrimonioSubstituto = rstRetornaDadosPatrimonio!ID_Produto
                                                   If Not IsNull(rstRetornaDadosPatrimonio!Codigo) Then CodigoEquipamentoSubstituto = rstRetornaDadosPatrimonio!Codigo
                                                   If Not IsNull(rstRetornaDadosPatrimonio!PATRIMONIO) Then CodigoPatrimonioSubstituto = rstRetornaDadosPatrimonio!PATRIMONIO
                                                   If Not IsNull(rstRetornaDadosPatrimonio!DescricaoResumida) Then DescricaoEquipamentoSubstituto = rstRetornaDadosPatrimonio!DescricaoResumida
                                                   If Not IsNull(rstRetornaDadosPatrimonio!ValorVenda) Then ValorPatrimonioSubstituto = rstRetornaDadosPatrimonio!ValorVenda
                                               End If
                                               
                                     
                                               'Retorna os dados do equipamento locado - Prazo, Preço
                                               Dim rstRetornaDadosPatrimonioNoContrato As New ADODB.Recordset
                                               Dim cmdRetornaDadosPatrimonioNoContrato As New ADODB.Command
                                               Dim QuantidadeSubstituida As Integer
                                               
                                               QuantidadeSubstituida = CDbl(MSHFlexGrid.TextMatrix(CountDetalhes, 8))
                                               
                                               Set cmdRetornaDadosPatrimonioNoContrato.ActiveConnection = CnnConexao
                                                   cmdRetornaDadosPatrimonioNoContrato.CommandText = "SPVendas_ReturnDadosPatrimonioSubstituido"
                                               Set rstRetornaDadosPatrimonioNoContrato = cmdRetornaDadosPatrimonioNoContrato.Execute(, Array(vrtIDOrcamento, MSHFlexGrid.TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                               If rstRetornaDadosPatrimonioNoContrato.RecordCount > 0 Then
                                                    'Inclui outro equipamento
                                                    CnnConexao.Execute "Insert into Vendas_OrcamentosEquipamento (ID_Empresa, ID_Orcamento, ID_Equipamento, Codigo, Descricao, Patrimonio, Preco, UnidadeMedida, Dias, Quantidade, Desconto, Valor, Total, QuantidadeDevolvida, DataCadastro) " & _
                                                                       "Values " & _
                                                                       "(" & EmpresaID & ", " & vrtIDOrcamento & ", " & IDPatrimonioSubstituto & ", '" & CodigoEquipamentoSubstituto & "', '" & DescricaoEquipamentoSubstituto & "', '" & PatrimonioSubstituto & "', " & Replace(Replace(ValorPatrimonioSubstituto, ".", ""), ",", ".") & ", '" & rstRetornaDadosPatrimonioNoContrato!UnidadeMedida & _
                                                                             "', '" & rstRetornaDadosPatrimonioNoContrato!Dias & "', " & QuantidadeSubstituida & ", " & Replace(Replace(rstRetornaDadosPatrimonioNoContrato!Desconto, ".", ""), ",", ".") & ", " & Replace(Replace(rstRetornaDadosPatrimonioNoContrato!Valor, ".", ""), ",", ".") & ", " & _
                                                                          Replace(Replace(rstRetornaDadosPatrimonioNoContrato!Total, ".", ""), ",", ".") & ", 0,'" & Date & "')"
                                    
                                               End If
                                    
                                    
                                    End If
                
                            End If
             Next
             
             For CountDetalhes = 1 To MSHFlexGridAcessorios.Rows - 1
                 If MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1) <> "" And MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) <> "" And MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) <> "" And MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8) <> "" And MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 9) <> "" Then
                    If MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 4) <> MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8) Then
                         'inclui 1 acessorio e altera a quantidade do outro
                          CnnConexao.Execute "Insert into Vendas_OrcamentosAcessorios (ID_Empresa, ID_Orcamento, ID_Acessorio, Codigo, Descricao, Unidade, Quantidade, Desconto, Valor, Total, QuantidadeDevolvida, DataCadastro) " & _
                                             "Values " & _
                                             "(" & EmpresaID & ", " & vrtIDOrcamento & ", " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 9) & ", '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) & "', '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) & "', 'UN', " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8) & ", 0, 0, 0, 0, '" & Date & "')"
                         'atualiza o Acessorio no Orçamento
                         CnnConexao.Execute "Update Vendas_OrcamentosAcessorios set " & _
                                            " Quantidade = " & CDbl(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 4)) - CDbl(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8)) & _
                                            " Where Vendas_OrcamentosAcessorios.ID_Orcamento = " & vrtIDOrcamento & " and Codigo =  '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1) & "'"
                     
                    Else
                        'atualiza o Acessorio no Orçamento
                        CnnConexao.Execute "Update Vendas_OrcamentosAcessorios set " & _
                                          "   ID_Acessorio = " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 9) & _
                                          " , Codigo = '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) & "'" & _
                                          " , Descricao = '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) & "'" & _
                                          " , Quantidade = " & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8) & _
                                          " Where Vendas_OrcamentosAcessorios.ID_Orcamento = " & vrtIDOrcamento & " and Codigo =  '" & MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1) & "'"
                    End If
                End If
             Next
             If FlagModuloMObile Then ExportarSubstituicao
             
             MsgBox "Substituição Efetivada com Sucesso. ", vbExclamation, "Substituição de Equipamentos"
             
             
             Set rstSubstituicoes = CreateObject("ADODB.RecordSet")
             Set rstSubstituicoes.ActiveConnection = CnnConexao
             rstSubstituicoes.Open sqlRequisicao, , adOpenKeyset, adCmdTable
             rstSubstituicoes.MoveLast
             SToLoad txtIDSubstituicao.Text
             FrameEfetivarSubstituicao.Visible = False
GoSToEfetivar:
            S_EndOFMessage
            Exit Sub

ErrEfetivar:
          MsgBox "Ocorreu um erro e a Substituição NÃO foi Efetivada. ", vbExclamation, "Substituição NÃO Efetivada"
End Sub
Private Sub SToSave()
        On Error GoTo errGoSToSave
        
        If vrtStatus.Text = "EFETIVADA" Then
               S_ErroBox "Esta Substituição já foi Efetivada. Não pode ser alterada. ", "Faça uma nova substituição ", "Verificação de Dados..."
               Exit Sub
        End If
        
       ' If txtIDSubstituicao.Text <> vbNullString Then
       '        S_ErroBox "Orçamento de Substituição não pode ser alterado. ", "Faça uma nova substituição ", "Verificação de Dados..."
       '        Exit Sub
       ' End If

        Dim IDRequisicao As Long
        
        If txtIDSubstituicao.Text <> vbNullString Then
               If MsgBox("Substituição já Cadastrada!" & vbCrLf & "Deseja realmente Alterar?", _
                                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                "Pedido de Alteração.") = vbNo Then GoTo GoSToSave
        End If
              S_Message "Gravando"
                  With rstSubstituicoes
                          If txtIDSubstituicao.Text = vbNullString Then .AddNew
                          
                          !ID_Empresa = EmpresaID
                          !ID_Orcamento = vrtIDOrcamento
                          !Contrato = IIf(IsNull(txtContrato.Text), vbNullString, txtContrato.Text)
                          !subcontrato = IIf(IsNull(txtSubContrato.Text), vbNullString, txtSubContrato.Text)
                          !Observacao = IIf(IsNull(txtObservacao.Text), vbNullString, txtObservacao.Text)
                          If actData.Text <> vbNullString Then !data = IIf(IsNull(actData.Text), vbNullString, actData.Text)
                          If ActDataPrevisaoRetirada.Text <> vbNullString Then !DataPrevisao = IIf(IsNull(ActDataPrevisaoRetirada.Text), vbNullString, ActDataPrevisaoRetirada.Text)
                          If MaskHoraRetirada.Text <> vbNullString Then !HoraRetirada = IIf(IsNull(MaskHoraRetirada.Text), vbNullString, MaskHoraRetirada.Text)
                          !Elaborado = pUsuarioLogado
                          !ID_Cliente = IDCliente
                          !FlagSubstituicaoEfetivada = False
                          If IsNull(!DataCadastro) Then !DataCadastro = Date
                          .Update
                          Let IDRequisicao = !ID_Substituicao
                   End With

                   Rem *** ITEM DA REQUISIÇÃO **************************
                   S_Message "Gravando os detalhes da Substituição"
                            CnnConexao.Execute "Delete * from Vendas_SubstituicaoItens Where ID_Substituicao = " & IDRequisicao
                         
                            Dim cmdInsetItens As New ADODB.Command
                            Dim parInsetItens As New ADODB.Parameter
                            Dim axDataSubstituicao As String
                            Dim axPatrimonioAtual As String
                            Dim axSubLocacao As String
                             
                            With cmdInsetItens
                                 Set .ActiveConnection = CnnConexao
                                 For CountDetalhes = 1 To MSHFlexGrid.Rows - 1
                                    If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 4)) <> vbNullString And Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 5)) <> vbNullString And Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                                        axDataSubstituicao = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 5) = "", vbNullString, MSHFlexGrid.TextMatrix(CountDetalhes, 5))
                                        axPatrimonioAtual = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 6) = "", vbNullString, MSHFlexGrid.TextMatrix(CountDetalhes, 6))
                                        axSubLocacao = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 8) = "", vbNullString, MSHFlexGrid.TextMatrix(CountDetalhes, 8))
                                        
                                        rstSubstituicoesItens.AddNew
                                        rstSubstituicoesItens!ID_Empresa = EmpresaID
                                        rstSubstituicoesItens!ID_Substituicao = IDRequisicao
                                        rstSubstituicoesItens!ID_Equipamento = MSHFlexGrid.TextMatrix(CountDetalhes, 0)
                                        rstSubstituicoesItens!Codigo = MSHFlexGrid.TextMatrix(CountDetalhes, 1)
                                        rstSubstituicoesItens!Descricao = MSHFlexGrid.TextMatrix(CountDetalhes, 2)
                                        rstSubstituicoesItens!PATRIMONIO = MSHFlexGrid.TextMatrix(CountDetalhes, 3)
                                        rstSubstituicoesItens!quantidade = MSHFlexGrid.TextMatrix(CountDetalhes, 4)
                                        rstSubstituicoesItens!DataSubstituicao = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 5) = "", Null, MSHFlexGrid.TextMatrix(CountDetalhes, 5))
                                        rstSubstituicoesItens!PatrimonioAtual = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 6) = "", Null, MSHFlexGrid.TextMatrix(CountDetalhes, 6))
                                        rstSubstituicoesItens!DescricaoAtual = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 7) = "", Null, MSHFlexGrid.TextMatrix(CountDetalhes, 7))
                                        rstSubstituicoesItens!QuantidadeSubstituida = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 8) = "", 1, MSHFlexGrid.TextMatrix(CountDetalhes, 8))
                                        rstSubstituicoesItens!SubLocacao = IIf(MSHFlexGrid.TextMatrix(CountDetalhes, 9) = "", Null, MSHFlexGrid.TextMatrix(CountDetalhes, 9))
                                        rstSubstituicoesItens!DataCadastro = Date
                                        rstSubstituicoesItens.Update
                                        rstSubstituicoesItens.Requery
                                        
                                    'atualiza o Cliente no Patrimonio, se for informado o Patrimonio
                                   ' If Trim(MSHFlexGrid.TextMatrix(CountDetalhes, 5)) <> vbNullString Then
                                   '         Dim AxContrato As String
                                   '
                                   '         Set cmdAtualizaPatrimonio.ActiveConnection = CnnConexao
                                   '             cmdAtualizaPatrimonio.CommandText = "SPVendas_ReturnPatrimonioCliente"
                                   '         Set rstAtualizaPatrimonio = cmdAtualizaPatrimonio.Execute(, Array(MSHFlexGrid.TextMatrix(CountDetalhes, 0), MSHFlexGrid.TextMatrix(CountDetalhes, 3)), adCmdStoredProc)
                                   '         If rstAtualizaPatrimonio.RecordCount > 0 Then
                                   '                 AxContrato = txtContrato.Text & "/" & txtSubContrato.Text
                                   '                 CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = " & IDCliente & ", " & _
                                   '                                    " ID_Pedido = " & vrtIDOrcamento & ", " & _
                                   '                                    " Contrato = '" & AxContrato & "' " & _
                                   '                                    " Where ID_Produto = " & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 5) & "'"
                                   '
                                   '              'libera o patrimonio anterior
                                   '             CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = 0, " & _
                                   '                                " ID_Pedido = 0, " & _
                                   '                                " ID_Obra = 0, " & _
                                   '                                " Contrato = null " & _
                                   '                                " Where ID_Produto = " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"
                                   '         End If
                                   '         'atualiza o Patrimonio no Orçamento
                                   '         CnnConexao.Execute "Update Vendas_OrcamentosEquipamento set Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 5) & "'" & _
                                   '                            " , ID_Equipamento = " & MSHFlexGrid.TextMatrix(CountDetalhes, 7) & _
                                   '                            " , Codigo = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 8) & "'" & _
                                   '                            " , Descricao = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 9) & "'" & _
                                   '                            " , Preco = '" & Replace(Replace(MSHFlexGrid.TextMatrix(CountDetalhes, 10), ".", ""), ",", ".") & "'" & _
                                   '                            " Where Vendas_OrcamentosEquipamento.ID_Orcamento = " & vrtIDOrcamento & " and ID_Equipamento =  " & MSHFlexGrid.TextMatrix(CountDetalhes, 0) & " and Patrimonio = '" & MSHFlexGrid.TextMatrix(CountDetalhes, 3) & "'"

                                   ' End If
                                    
                                 End If
                                 Next
                                 Set cmdAtualizaPatrimonio = Nothing
                            End With
                             
                            'Gravando Acessorios Substituidos
                            CnnConexao.Execute "Delete * from Vendas_SubstituicaoAcessorios Where ID_Substituicao = " & IDRequisicao
                             
                            Dim cmdInsertAcessorios As New ADODB.Command
                            Dim parInsertAcessorios  As New ADODB.Parameter
                             
                            With cmdInsertAcessorios
                                 Set .ActiveConnection = CnnConexao
                                 For CountDetalhes = 1 To MSHFlexGridAcessorios.Rows - 1
                                    If Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1)) <> vbNullString And Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5)) <> vbNullString And Trim(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6)) <> vbNullString Then
                                                         
                                        rstSubstituicoesAcessorios.AddNew
                                        rstSubstituicoesAcessorios!ID_Empresa = EmpresaID
                                        rstSubstituicoesAcessorios!ID_Substituicao = IDRequisicao
                                        rstSubstituicoesAcessorios!ID_Acessorio = MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 0)
                                        rstSubstituicoesAcessorios!Codigo = MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 1)
                                        rstSubstituicoesAcessorios!Descricao = MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 2)
                                        rstSubstituicoesAcessorios!Unidade = MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 3)
                                        rstSubstituicoesAcessorios!quantidade = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 4) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 4))
                                        rstSubstituicoesAcessorios!CodigoSubstituido = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 5))
                                        rstSubstituicoesAcessorios!DescricaoSubstituido = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 6))
                                        rstSubstituicoesAcessorios!DataSubstituicao = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 7) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 7))
                                        rstSubstituicoesAcessorios!QuantidadeSubstituida = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 8))
                                        rstSubstituicoesAcessorios!ID_AcessorioSubstituido = IIf(MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 9) = "", Null, MSHFlexGridAcessorios.TextMatrix(CountDetalhes, 9))
                                        rstSubstituicoesAcessorios!DataCadastro = Date
                                        rstSubstituicoesAcessorios.Update
                                        rstSubstituicoesAcessorios.Requery
                                    End If
                                  Next
                             End With
                         SToNew
                         txtAutomatico.Text = IDRequisicao
                         MsgBox "Substituição Efetuada com Sucesso!" & vbCrLf & "Para Efetivar a substituição clique em Efetivar", vbExclamation + vbOKOnly, "Atualização de Dados"
GoSToSave:

errGoSToSave:
   
    S_EndOFMessage
End Sub

Private Sub SToNew()
    
       On Error GoTo errGoSToNew

        Dim Controles As Control
        
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is Combo Then Controles.id = 0
        Next
        actData.Text = vbNullString
        ActDataPrevisaoRetirada.Text = vbNullString
        MaskHoraRetirada.Mask = vbNullString
        MaskHoraRetirada.Text = vbNullString
        MaskHoraRetirada.Text = "__:__"
        
        LabelCodigo.Caption = "0000"
        vrtStatus.Text = "NÃO EFETIVADA"
        SGradeTitulo

        txtContrato.SetFocus
        S_EndOFMessage
        Exit Sub

errGoSToNew:
   
    S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub MSHFlexGrid_KeyPress(KeyAscii As Integer)
          On Error GoTo errMshfDetalhesKeyPress

          Dim QuantidadeXValor As Currency
          Dim Cmd As New ADODB.Command

          With MSHFlexGrid
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 5 'Data Substituicao
                                          If Trim(.Text) = vbNullString Then
                                             .Col = 5
                                             .SetFocus
                                             Exit Sub
                                          End If
                                          If IsDate(.Text) Then
                                               .Col = 6
                                          Else
                                                S_ErroBox "Data Invalida. ", "Digite uma Data correta ", "Verificação de Dados..."
                                                .SetFocus
                                                Exit Sub
                                          End If
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                    Case 6 'Patrimonio Atual
                                          If Trim(.Text) = vbNullString Then
                                               .Col = 6
                                               .SetFocus
                                                Exit Sub
                                          End If
                                          'Verifica se o Patrimonio existe
                                          Set cmdPatrimonio.ActiveConnection = CnnConexao
                                               cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioSubstituicao"
                                           Set rstPatrimonio = cmdPatrimonio.Execute(, .TextMatrix(.Row, .Col), adCmdStoredProc)
                                           If rstPatrimonio.RecordCount > 0 Then
                                               If rstPatrimonio!ID_Cliente > 0 And Not rstPatrimonio!FlagControlarEstoque Then
                                                   S_ErroBox "Este Patrimonio está locado no cliente '" & rstPatrimonio!Cliente & "'", _
                                                             "Equipamento está locado.", _
                                                             "Validação de Campo..."
                                                  .Text = vbNullString
                                                  .Col = 5:  .SetFocus
                                                   Exit Sub
                                               End If
                                               .TextMatrix(.Row, 7) = rstPatrimonio!DescricaoResumida
                                               .TextMatrix(.Row, 10) = rstPatrimonio!ID_Produto
                                               .TextMatrix(.Row, 11) = rstPatrimonio!Codigo
                                               .TextMatrix(.Row, 13) = rstPatrimonio!ValorVenda
                                                If EmpresaCNPJ = "21.182.022/0001-90" Then
                                                        If .TextMatrix(.Row, 7) <> "" Then
                                                           .TextMatrix(.Row, 7) = .TextMatrix(.Row, 7) & " " & IIf(IsNull(rstPatrimonio!NotaFiscal), vbNullString, rstPatrimonio!NotaFiscal) & " " & IIf(IsNull(rstPatrimonio!Situacao), vbNullString, rstPatrimonio!Situacao)
                                                        End If
                                               End If
                                               .Col = 8:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                               Exit Sub
                                           Else
                                               S_ErroBox "Patrimonio não foi localizado", _
                                                        "Verifique se houve o cadastro deste Patrimonio para este equipamento.", _
                                                        "Validação de Campo..."
                                              .Col = vbNullString: .Col = 6:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                              Exit Sub
                                           End If
                                    Case 8 'Quantidade
                                         If Trim(.Text) = vbNullString Then .Text = 1
                                         .Col = 9
                                         
                                    Case 9 'Sub Locação
                                         If Trim(.Text) = vbNullString Then
                                            With MSHFlexGrid
                                                 .Row = 1: .Col = 4
                                                 .SetFocus
                                            End With
                                         Else
                                            If .Rows > .Row Then .Row = .Row + 1
                                         End If
                                    End Select
                        Case vbKeyBack
                             If .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Or .Col = 9 Then
                                If Trim(.Text) <> vbNullString Then
                                   S_ToMarkActiveCell .Col, .Row, MSHFlexGrid
                                   .Text = Left(.Text, Len(.Text) - 1)
                                End If
                             End If
                        Case Else
                             If .Col = 5 Or .Col = 6 Or .Col = 7 Or .Col = 8 Or .Col = 9 Then .Text = .Text + Chr(KeyAscii)
                                   
                 End Select
            End With

            Exit Sub

errMshfDetalhesKeyPress:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro na celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
End Sub



Private Sub MSHFlexGridAcessorios_KeyPress(KeyAscii As Integer)
          On Error GoTo errMshfDetalhesKeyPress
      
          Dim Axcont As Integer
          Dim CelulaAnterior As Integer
          Dim Cmd As New ADODB.Command

          With MSHFlexGridAcessorios
                 Select Case KeyAscii
                        Case vbKeyReturn
                             Select Case .Col
                                    Case 1 'Equipamento
                                        If Trim(.Text) = vbNullString Then
                                             SToSave
                                        Else
                                            .Col = 5
                                            .SetFocus
                                        End If
                                    Case 2 'Quantidade
                                            .Col = 5
                                            .SetFocus
                                    Case 3 'Valor Unitario
                                            .Col = 5
                                            .SetFocus
                                    Case 4 'Valor Unitario
                                            .Col = 5
                                            .SetFocus
                                    Case 5 'Acessorio Atual
                                         If Trim(.Text) = vbNullString Then
                                               .Col = 5
                                               .SetFocus
                                                Exit Sub
                                          End If
                                          'Verifica se o Acessorio existe
                                          Set cmdPatrimonio.ActiveConnection = CnnConexao
                                               cmdPatrimonio.CommandText = "SPVendas_ReturnComponentes"
                                           Set rstPatrimonio = cmdPatrimonio.Execute(, .TextMatrix(.Row, .Col), adCmdStoredProc)
                                           If rstPatrimonio.RecordCount > 0 Then
                                               .TextMatrix(.Row, 6) = IIf(IsNull(rstPatrimonio!DescricaoResumida), vbNullString, rstPatrimonio!DescricaoResumida)
                                               .TextMatrix(.Row, 9) = rstPatrimonio!ID_Componente
                                               .Col = 7:  .SetFocus
                                               S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                               If .TextMatrix(.Row, 7) = "" Then .TextMatrix(.Row, 7) = Date
                                               Exit Sub
                                           Else
                                               S_ErroBox "Acessório não foi localizado", _
                                                          "Verifique se houve o cadastro deste Acessório.", _
                                                          "Validação de Campo..."
                                              .Col = vbNullString: .Col = 5:  .SetFocus
                                              S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                              Exit Sub
                                           End If
                                           
                                    
                                    
                                    Case 7 'Data da Substitução
                                         If Trim(.Text) = vbNullString Then
                                             .Col = 7
                                             .SetFocus
                                             Exit Sub
                                          End If
                                          If IsDate(.Text) Then
                                               .Col = 8
                                          Else
                                                S_ErroBox "Data Invalida. ", "Digite uma Data correta ", "Verificação de Dados..."
                                                .SetFocus
                                                Exit Sub
                                          End If
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                    Case 8 'Qtdade Atual
                                          If Trim(.Text) = vbNullString Then
                                               .Col = 8
                                               .SetFocus
                                                Exit Sub
                                          Else
                                            If .Rows > .Row Then .Row = .Row + 1
                                            .Col = 1
                                            .SetFocus
                                          End If
                                          S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                   End Select
                           Case vbKeyBack
                                If .Col = 5 Or .Col = 7 Or .Col = 8 Then
                                   If Trim(.Text) <> vbNullString Then
                                      'S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                      .Text = Left(.Text, Len(.Text) - 1)
                                   End If
                                End If
                                If .Col = 5 Or .Col = 7 Or .Col = 8 Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                   .Text = vbNullString
                                End If
                           Case 44
                                If .Col = 5 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
                           Case Else
                                If .Col = 5 Or .Col = 7 Or .Col = 8 Then .Text = .Text + Chr(KeyAscii)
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

Private Sub txtAutomatico_Change()
        S_Message "Busca pelo orçamento..."
                   If Trim(txtAutomatico.Text) <> vbNullString Then
                      With rstSubstituicoes
                           If .RecordCount > 0 Then .MoveFirst
                              .Find "ID_Substituicao =" & txtAutomatico.Text
                              If Not .EOF Then SToLoad !ID_Substituicao
                      End With
                    End If

        S_EndOFMessage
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

        S_Message "Acionando Janela de Requisicao..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Me.Left = (HBSLoc.Width - Me.Width) / 2
                  Me.Top = 60
                   S_BackColor Me
                  vrtIDRequisicao.BackColor = RGB(192, 223, 239)
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_Substituicao") Then GoTo GoF_ResearchTables
                  If Not F_ResearchTables("Vendas_SubstituicaoItens") Then GoTo GoF_ResearchTables
                 

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let sqlRequisicao = "Select * From Vendas_Substituicao " & _
                                      "Where (((Vendas_Substituicao.FlagExclusao)=False) and ((Vendas_Substituicao.ID_Empresa)=" & EmpresaID & "))" & _
                                      " order by ID_Substituicao"

                  Let sqlSubstituicoesItens = "Select * From Vendas_SubstituicaoItens " & _
                                              "Where (((Vendas_SubstituicaoItens.FlagExclusao)=False) and ((Vendas_SubstituicaoItens.ID_Empresa)=" & EmpresaID & "))"
                                                   
                   Let sqlSubstituicoesAcessorios = "Select * From Vendas_SubstituicaoAcessorios " & _
                                                    "Where Vendas_SubstituicaoAcessorios.FlagExclusao=False "
        S_Message "Abrindo o arquivo de Orçamentos..."
                  Set rstSubstituicoes = CreateObject("ADODB.RecordSet")
                  Set rstSubstituicoes.ActiveConnection = CnnConexao
                  rstSubstituicoes.Open sqlRequisicao, , adOpenKeyset, adCmdTable

        S_Message "Abrindo o arquivo de Orçamentos Equipamentos..."
                  Set rstSubstituicoesItens = CreateObject("ADODB.RecordSet")
                  Set rstSubstituicoesItens.ActiveConnection = CnnConexao
                  rstSubstituicoesItens.Open sqlSubstituicoesItens, , adOpenKeyset, adCmdTable
                  
        S_Message "Abrindo o arquivo de Orçamentos Acessorios..."
                  Set rstSubstituicoesAcessorios = CreateObject("ADODB.RecordSet")
                  Set rstSubstituicoesAcessorios.ActiveConnection = CnnConexao
                  rstSubstituicoesAcessorios.Open sqlSubstituicoesAcessorios, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstSubstituicoes.AbsolutePosition, rstSubstituicoes.RecordCount, Me
                  SGradeTitulo
                  vrtElaborado = pUsuarioLogado
                  txtContrato.SetFocus
                  
        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            Exit Sub

errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstSubstituicoes.Close
        Set rstSubstituicoes = Nothing
        rstSubstituicoesItens.Close
        Set rstSubstituicoesItens = Nothing
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If Len(txtContrato.Text) < 5 Then txtContrato.Text = F_Zero(txtContrato.Text, 5)
            Dim rstDadosContrato As New ADODB.Recordset
            Dim cmdDadosContrato As New ADODB.Command
         
            Set cmdDadosContrato.ActiveConnection = CnnConexao
                cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
            Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
            With rstDadosContrato
                If .RecordCount > 0 Then
                   If !Situacao = "ENCERRADO" Then
                       S_ErroBox "Contrato já encerrado.", _
                                 "Informe um contrato em vigência.", _
                                 "Consistência de Dados"
                       Exit Sub
                   End If
               End If
            End With
            SDadosContrato
            SEquipamentosContrato
            txtObservacao.SetFocus
        End If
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
        If KeyAscii = vbKeyReturn Then actData.SetFocus
End Sub

Private Sub txtObservacao_LostFocus()
         txtObservacao.BackColor = IniColorLostFocus
End Sub



