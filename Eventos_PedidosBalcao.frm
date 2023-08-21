VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form EventosPedidosBalcaoNew 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pedido Balcão"
   ClientHeight    =   8145
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   16230
   Icon            =   "Eventos_PedidosBalcao.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8145
   ScaleWidth      =   16230
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameFinalizar 
      Height          =   8655
      Left            =   0
      TabIndex        =   42
      Top             =   8200
      Visible         =   0   'False
      Width           =   16215
      Begin VB.TextBox txtValorRecebido 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   7080
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   48
         Text            =   "0,00"
         Top             =   4920
         Width           =   2415
      End
      Begin VB.TextBox txtValorRecebidoCartaoCredito 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   7080
         MaxLength       =   12
         TabIndex        =   47
         Text            =   "0,00"
         Top             =   3120
         Width           =   2415
      End
      Begin VB.TextBox txtValorRecebidoBoleto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   9840
         MaxLength       =   12
         TabIndex        =   46
         Text            =   "0,00"
         Top             =   3120
         Width           =   2415
      End
      Begin VB.TextBox txtValorRecebidoDinheiro 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   7080
         MaxLength       =   12
         TabIndex        =   45
         Text            =   "0,00"
         Top             =   1320
         Width           =   2415
      End
      Begin VB.TextBox txtValorRecebidoCartaoDebito 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   9840
         MaxLength       =   12
         TabIndex        =   44
         Text            =   "0,00"
         Top             =   1320
         Width           =   2415
      End
      Begin VB.TextBox txtValorTroco 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   735
         Left            =   9840
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   43
         Text            =   "0,00"
         Top             =   4920
         Width           =   2415
      End
      Begin mccommandv102.mcroundbutton TotalVenda 
         Height          =   1455
         Left            =   2040
         TabIndex        =   49
         ToolTipText     =   "Fechar Orçamento "
         Top             =   1320
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   2566
         Caption         =   "0,00"
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   8
         Left            =   6240
         TabIndex        =   50
         ToolTipText     =   "Fechar Venda"
         Top             =   6240
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1931
         Caption         =   "F8 -Concluir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   8421504
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   9
         Left            =   10440
         TabIndex        =   51
         Top             =   6240
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1931
         Caption         =   "F9 - Voltar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial Black"
            Size            =   9.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   8421504
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL R$"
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
         Height          =   480
         Index           =   5
         Left            =   2160
         TabIndex        =   58
         Top             =   840
         Width           =   2190
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Recebido"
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
         Height          =   735
         Left            =   7080
         TabIndex        =   57
         Top             =   4440
         Width           =   2535
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Boleto"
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
         Height          =   735
         Left            =   9840
         TabIndex        =   56
         Top             =   2640
         Width           =   2175
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Dinheiro"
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
         Height          =   735
         Left            =   7080
         TabIndex        =   55
         Top             =   840
         Width           =   2775
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Débito"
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
         Height          =   495
         Left            =   9840
         TabIndex        =   54
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Crédito"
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
         Height          =   495
         Left            =   7080
         TabIndex        =   53
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Troco"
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
         Height          =   735
         Left            =   9840
         TabIndex        =   52
         Top             =   4440
         Width           =   2535
      End
      Begin VB.Image Image1 
         Height          =   8865
         Left            =   0
         Picture         =   "Eventos_PedidosBalcao.frx":058A
         Top             =   120
         Width           =   16800
      End
   End
   Begin VB.Frame FrameEstoque 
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
      Height          =   8055
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   14055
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
         Left            =   -120
         MaxLength       =   20
         TabIndex        =   18
         Top             =   4560
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox TxtTotalPedido 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   480
         Left            =   12000
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   17
         Text            =   "0,00"
         Top             =   7200
         Width           =   1935
      End
      Begin VB.TextBox txtTotalItens 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         Height          =   360
         Left            =   12000
         Locked          =   -1  'True
         MaxLength       =   12
         TabIndex        =   16
         Text            =   "0,00"
         Top             =   6480
         Width           =   1935
      End
      Begin VB.Frame Frame3 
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
         Height          =   4575
         Left            =   120
         TabIndex        =   14
         Top             =   1800
         Width           =   13815
         Begin VB.TextBox txtUnidade 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   7440
            MaxLength       =   20
            TabIndex        =   41
            ToolTipText     =   "Quantidade "
            Top             =   435
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtLinhaGridEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   840
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   40
            Top             =   1680
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtIDEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   240
            MaxLength       =   20
            TabIndex        =   39
            Top             =   1680
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.TextBox txtValorDesconto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   10320
            MaxLength       =   20
            TabIndex        =   36
            ToolTipText     =   "Valor Desconto"
            Top             =   435
            Width           =   1095
         End
         Begin VB.CommandButton CMDGravar 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            Caption         =   "Gravar"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   12720
            MaskColor       =   &H00FF0000&
            Style           =   1  'Graphical
            TabIndex        =   30
            ToolTipText     =   "Gravar Item"
            Top             =   240
            Width           =   960
         End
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
            Index           =   1
            Left            =   1950
            TabIndex        =   29
            Tag             =   "Pesquisar Equipamentos"
            Top             =   435
            Width           =   375
         End
         Begin VB.TextBox txtEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   315
            Left            =   120
            MaxLength       =   20
            TabIndex        =   28
            ToolTipText     =   "Codigo do Equipamento"
            Top             =   435
            Width           =   1815
         End
         Begin VB.TextBox txtDescricao 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   315
            Left            =   2400
            Locked          =   -1  'True
            MaxLength       =   150
            TabIndex        =   27
            ToolTipText     =   "Descrição do Equipamento"
            Top             =   435
            Width           =   5895
         End
         Begin VB.TextBox txtQuantidade 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   8400
            MaxLength       =   20
            TabIndex        =   26
            ToolTipText     =   "Quantidade "
            Top             =   435
            Width           =   615
         End
         Begin VB.TextBox txtValorUnitario 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   9120
            MaxLength       =   20
            TabIndex        =   25
            ToolTipText     =   "Valor Unitário"
            Top             =   435
            Width           =   1095
         End
         Begin VB.TextBox txtValorTotal 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   11520
            MaxLength       =   20
            TabIndex        =   24
            ToolTipText     =   "Valor Total"
            Top             =   435
            Width           =   1095
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGrid 
            Height          =   3615
            Left            =   120
            TabIndex        =   15
            Top             =   840
            Width           =   13575
            _ExtentX        =   23945
            _ExtentY        =   6376
            _Version        =   393216
            FixedCols       =   0
            FocusRect       =   2
            ScrollBars      =   2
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
               Weight          =   400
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
            Caption         =   "Desconto"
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
            Left            =   10320
            TabIndex        =   37
            Top             =   195
            Width           =   930
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Codigo"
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
            Left            =   120
            TabIndex        =   35
            Top             =   195
            Width           =   660
         End
         Begin VB.Label LabelOrcamento 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição"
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
            Index           =   37
            Left            =   2400
            TabIndex        =   34
            Top             =   195
            Width           =   960
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Qtde."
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
            Left            =   8400
            TabIndex        =   33
            Top             =   195
            Width           =   555
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Vr. Unitário"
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
            Left            =   9120
            TabIndex        =   32
            Top             =   195
            Width           =   1110
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Vr. Total"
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
            Left            =   11520
            TabIndex        =   31
            Top             =   195
            Width           =   870
         End
      End
      Begin VB.TextBox txtTotalDesconto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   360
         Left            =   12000
         MaxLength       =   12
         TabIndex        =   13
         Text            =   "0,00"
         Top             =   6840
         Width           =   1935
      End
      Begin VB.Frame Frame9 
         Height          =   1575
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   4455
         Begin VB.TextBox txtIDVendasPedido 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   675
            Left            =   1080
            MaxLength       =   6
            TabIndex        =   11
            Top             =   600
            Width           =   2055
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Orçamento:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   375
            Index           =   0
            Left            =   1080
            TabIndex        =   12
            Top             =   240
            Width           =   2055
         End
      End
      Begin VB.Frame Frame10 
         Height          =   1575
         Left            =   4680
         TabIndex        =   7
         Top             =   240
         Width           =   9255
         Begin SimpleCombo.Combo CboCliente 
            Height          =   315
            Left            =   120
            TabIndex        =   8
            Top             =   360
            Width           =   6375
            _ExtentX        =   11245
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
         Begin rdActiveDate.ActiveDate actData 
            Height          =   315
            Left            =   6720
            TabIndex        =   22
            Top             =   360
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
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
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
            Index           =   10
            Left            =   6720
            TabIndex        =   23
            Top             =   120
            Width           =   555
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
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
            Index           =   1
            Left            =   120
            TabIndex        =   9
            Top             =   120
            Width           =   765
         End
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   975
         Index           =   7
         Left            =   120
         TabIndex        =   38
         ToolTipText     =   "Fechar Orçamento "
         Top             =   6600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1720
         Caption         =   "F3 - Finalizar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1D382
         BackColor       =   14215660
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Total do Pedido:"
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
         Index           =   12
         Left            =   9840
         TabIndex        =   21
         Top             =   7320
         Width           =   1755
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Itens"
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
         Index           =   8
         Left            =   9840
         TabIndex        =   20
         Top             =   6600
         Width           =   1440
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto: ( -- )"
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
         Index           =   11
         Left            =   9840
         TabIndex        =   19
         Top             =   6960
         Width           =   1545
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7935
      Left            =   14280
      ScaleHeight     =   7935
      ScaleWidth      =   2055
      TabIndex        =   0
      Top             =   240
      Width           =   2055
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   1
         Left            =   0
         TabIndex        =   1
         ToolTipText     =   "Relatórios"
         Top             =   0
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Imprimir"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1D56B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   2
         Left            =   0
         TabIndex        =   2
         ToolTipText     =   "Pesquisar Pedidos"
         Top             =   960
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Pesquisa   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1D768
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   3
         Left            =   0
         TabIndex        =   3
         ToolTipText     =   "Exclusão de Orçamentos "
         Top             =   1920
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Excluir        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1D971
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   5
         Left            =   0
         TabIndex        =   4
         ToolTipText     =   "Incluir um novo Orçamento "
         Top             =   2880
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Novo             "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1DB58
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Sair do Orçamento "
         Top             =   3840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   1296
         Caption         =   "Sair               "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_PedidosBalcao.frx":1DD3D
         BackColor       =   14215660
      End
   End
End
Attribute VB_Name = "EventosPedidosBalcaoNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim VersaoWin As String
Dim SqlViewVendas As String
Dim SqlViewVendasItem As String
Dim rstPedidosBalcao As New ADODB.Recordset
Dim rstPedidosBalcaoItem As New ADODB.Recordset
Dim rstSaidas As New ADODB.Recordset
Dim WhereIm As Boolean
Dim rstItem As New ADODB.Recordset
Dim cmdItem As New ADODB.Command

Private Sub SDadosEquipamento()
        On Error GoTo errorSdados
      
        If txtEquipamento.Text = vbNullString Then Exit Sub
        
        Dim rstEquipamento As New ADODB.Recordset
        Dim cmdEquipamento As New ADODB.Command
       
        Set cmdEquipamento.ActiveConnection = CnnConexao
            cmdEquipamento.CommandText = "SPVendas_ReturnEquipamentoOrcamento"
        Set rstEquipamento = cmdEquipamento.Execute(, Array(txtEquipamento.Text, EmpresaID), adCmdStoredProc)
        With rstEquipamento
             
             If .RecordCount > 0 Then
                txtIDEquipamento.Text = !ID_Produto
                If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
                txtQuantidade.Text = 1
                If Not IsNull(!UnidadeMedia) Then txtUnidade.Text = !UnidadeMedia
                If Not IsNull(!ValorVenda) Then txtValorUnitario.Text = Format(!ValorVenda, cMaskCurrency)
            Else
               S_ErroBox "Equipamento não foi localizado", _
                         "Verifique se houve o cadastro deste equipamento.", _
                         "Validação de Campo..."
               txtEquipamento.Text = vbNullString
               txtEquipamento.SetFocus
               Exit Sub
            End If
       End With
       rstEquipamento.Close
       Set rstEquipamento = Nothing
       Set cmdEquipamento = Nothing
       
errorSdados:

End Sub
Private Sub SIncluirEquipamento()
        On Error GoTo ErroIncluirEquipamento

        'If Not FVendas("Equipamento") Then GoTo GoStoIncluir
        If Not FVendas("Descricao") Then GoTo GoStoIncluir
        If Not FVendas("Quantidade") Then GoTo GoStoIncluir
        If Not FVendas("ValorUnitario") Then GoTo GoStoIncluir
        If Not FVendas("ValorDesconto") Then GoTo GoStoIncluir
        If Not FVendas("ValorTotal") Then GoTo GoStoIncluir
        
        With MSHFlexGrid
                 If txtLinhaGridEquipamento.Text <> vbNullString Then
                        .TextMatrix(txtLinhaGridEquipamento.Text, 0) = IIf(IsNull(txtIDEquipamento.Text), vbNullString, txtIDEquipamento.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 1) = IIf(IsNull(txtEquipamento.Text), vbNullString, txtEquipamento.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 2) = IIf(IsNull(txtDescricao.Text), vbNullString, txtDescricao.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 3) = IIf(IsNull(txtUnidade.Text), vbNullString, txtUnidade.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 4) = IIf(IsNull(txtQuantidade.Text), vbNullString, txtQuantidade.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 5) = IIf(IsNull(txtValorUnitario.Text), vbNullString, txtValorUnitario.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 6) = IIf(IsNull(txtValorDesconto.Text), vbNullString, txtValorDesconto.Text)
                        .TextMatrix(txtLinhaGridEquipamento.Text, 7) = Format(IIf(IsNull(txtValorTotal.Text), 0, txtValorTotal.Text), cMaskCurrency)
                 
                 Else
         
                        .TextMatrix(.Rows - 1, 0) = IIf(IsNull(txtIDEquipamento.Text), vbNullString, txtIDEquipamento.Text)
                        .TextMatrix(.Rows - 1, 1) = IIf(IsNull(txtEquipamento.Text), vbNullString, txtEquipamento.Text)
                        .TextMatrix(.Rows - 1, 2) = IIf(IsNull(txtDescricao.Text), vbNullString, txtDescricao.Text)
                        .TextMatrix(.Rows - 1, 3) = IIf(IsNull(txtUnidade.Text), vbNullString, txtUnidade.Text)
                        .TextMatrix(.Rows - 1, 4) = IIf(IsNull(txtQuantidade.Text), vbNullString, txtQuantidade.Text)
                        .TextMatrix(.Rows - 1, 5) = IIf(IsNull(txtValorUnitario.Text), vbNullString, txtValorUnitario.Text)
                        .TextMatrix(.Rows - 1, 6) = IIf(IsNull(txtValorDesconto.Text), vbNullString, txtValorDesconto.Text)
                        .TextMatrix(.Rows - 1, 7) = Format(IIf(IsNull(txtValorTotal.Text), 0, txtValorTotal.Text), cMaskCurrency)
                        .TextMatrix(.Rows - 1, 8) = Format(IIf(IsNull(txtValorTotal.Text), 0, txtValorTotal.Text), cMaskCurrency)
                        .AddItem vbNullString
                End If
               
                If .Rows = 2 Then .AddItem vbNullString
         End With
         SCalculoTotalNaGrade
         StoNewEquipamentos
         txtEquipamento.SetFocus

GoStoIncluir:
        S_EndOFMessage
ErroIncluirEquipamento:
        
End Sub
Private Sub StoNewEquipamentos()
        txtIDEquipamento.Text = vbNullString
        txtEquipamento.Text = vbNullString
        txtDescricao.Text = vbNullString
        txtUnidade.Text = vbNullString
        txtQuantidade.Text = vbNullString
        txtValorUnitario.Text = vbNullString
        txtValorDesconto.Text = vbNullString
        txtValorTotal.Text = vbNullString
        txtEquipamento.SetFocus
End Sub
Private Sub SCalculoTotalNaGrade()

          On Error Resume Next
          
          Dim pContadorLoop As Currency

          txtTotalItens.Text = "0,00"
          txtTotalDesconto.Text = "0,00"
          TxtTotalPedido.Text = "0,00"
          With MSHFlexGrid
                For pContadorLoop = 1 To .Rows - 1
                    txtTotalItens.Text = CDbl(txtTotalItens.Text) + IIf(Trim(.TextMatrix(pContadorLoop, 7)) = vbNullString, 0, CDbl(.TextMatrix(pContadorLoop, 7)))
                    txtTotalDesconto.Text = CDbl(txtTotalDesconto.Text) + IIf(Trim(.TextMatrix(pContadorLoop, 6)) = vbNullString, 0, CDbl(.TextMatrix(pContadorLoop, 6)))
                Next
          End With
          txtTotalItens.Text = Format(txtTotalItens.Text, cMaskCurrency)
          txtTotalDesconto.Text = Format(txtTotalDesconto.Text, cMaskCurrency)
          TxtTotalPedido.Text = Format(txtTotalItens.Text - txtTotalDesconto.Text, cMaskCurrency)
           
           S_EndOFMessage
End Sub


Private Function FValores()
        On Error Resume Next
        txtValorRecebido.Text = Format((CDbl(txtValorRecebidoDinheiro.Text) + CDbl(txtValorRecebidoCartaoDebito.Text)) + CDbl(txtValorRecebidoCartaoCredito.Text) + CDbl(txtValorRecebidoBoleto.Text), cMaskCurrency)
        txtValorTroco.Text = Format((CDbl(TxtTotalPedido.Text) - CDbl(txtValorRecebido.Text)), cMaskCurrency)
End Function
Private Sub SFecharPedido()
        On Error GoTo errFecharPedido

        If CDbl(txtValorRecebido.Text) <> CDbl(TotalVenda.Caption) Then
              S_ErroBox "Valor Recebido diferente do Valor Total. ", _
                        "Verifique os Valores Informados.", _
                        "Validação de Campo..."
               txtValorRecebidoDinheiro.SetFocus
               Exit Sub
        End If
        
        Dim FecharPedido As String
        
        If MsgBox("Confirma Fechamento do Orçamento?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                   "Fechamento do Orçamento.") = vbNo Then
           GoTo GoSToSave
        End If

        FecharPedido = "Update Vendas_PedidosBalcao set " & _
                       "  ValorDinheiro = " & Replace(Replace(txtValorRecebidoDinheiro.Text, ".", ""), ",", ".") & _
                       ", ValorCartaoDebito = " & Replace(Replace(txtValorRecebidoCartaoDebito.Text, ".", ""), ",", ".") & _
                       ", ValorCartaoCredito = " & Replace(Replace(txtValorRecebidoCartaoCredito.Text, ".", ""), ",", ".") & _
                       ", ValorBoleto = " & Replace(Replace(txtValorRecebidoBoleto.Text, ".", ""), ",", ".") & _
                       ", Status = 'FECHADO' " & _
                       ", DataFechamento = '" & Date & "'" & _
                       "  Where ID_PedidoBalcao = " & Val(txtIDVendasPedido.Text)

        CnnConexao.Execute (FecharPedido)
         
         FrameFinalizar.Visible = False
         SToLoadAlteracao txtIDVendasPedido.Text
         Exit Sub
         
GoSToSave:
         S_EndOFMessage
         Exit Sub
         
errFecharPedido:
        S_ErroBox "Erro no fechamento do orçamento", _
                  "Há informações incompativeis com o banco de dados.", _
                  "Validação de Fechamento"
End Sub
Private Function FVendas(argFields As String)
        On Error GoTo errorFVendas
        Dim Flag As Boolean
        Let Flag = True

        Select Case argFields
               Case "Data"
                    If actData.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data da requisição.", _
                                 "É necessário informar a data da requisição.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               Case "Cliente"
                    If CboCliente.id = 0 Then
                       S_ErroBox "Cliente não informado.", _
                                 "Informe o Cliente.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
               Case "Equipamento"
                    If actData.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data da requisição.", _
                                 "É necessário informar a data da requisição.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               
               Case "Recebido"
                    If txtValorRecebido.Text = 0 Then
                       S_ErroBox "Valor Recebido igual a Zero.", _
                                 "Informe o valor recebido desta venda.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               Case "Grid"
                    If MSHFlexGrid.Rows < 3 Then
                       S_ErroBox "Não há itens lançados no Orçamento.", _
                                 "Informe os itens do Orçamento.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
        End Select

        If Not Flag Then
            Select Case argFields
                   Case "Data": actData.SetFocus
                   Case "Cliente": CboCliente.SetFocus
                   Case "Recebido": FrameFinalizar.Visible = True: txtValorRecebidoDinheiro.SetFocus
                   Case "Grid": txtEquipamento.SetFocus
            End Select
        End If
        FVendas = Flag
        
errorFVendas:
         S_EndOFMessage
End Function


Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            SendKeysA 34, True
        Next
End Sub

Private Sub SExcluidoItem()
        Dim xExcluir As String

        On Error GoTo errSExcluidoItem

        With MSHFlexGrid
             .Col = 0: Let xExcluir = .Text
             .Col = 1: Let xExcluir = xExcluir & " - " & .Text

             If MsgBox(.Text & vbCrLf & "Deseja Realmente EXCLUIR este produto da Grade ?", _
                vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                "Pedido de Exclusão") = vbNo Then GoTo GoSExcluidoItem

             If .Rows = 2 Then
                Dim CountFor As Integer
                For CountFor = 1 To .Cols - 1
                    .TextMatrix(1, CountFor) = vbNullString
                Next
             Else
                .RemoveItem .Row
             End If
        End With
        SCalculoTotalNaGrade
        txtEquipamento.SetFocus

GoSExcluidoItem:
          S_EndOFMessage
          Exit Sub

errSExcluidoItem:
        Select Case Err.Number
               Case 30015
                    S_ErroBox "Não pode remover a última coluna da grade", _
                              "As linhas fixas das grades não pode ser removidas.", _
                              "Validação da linha da grade"
        End Select
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad

        SToNew

        With rstPedidosBalcao
               If .BOF Or .EOF Then GoTo GoSToLoad

               S_Message "Carregando da cabeça do Pedido."
                        txtIDVendasPedido.Text = F_Zero(!ID_PedidoBalcao, 5)
                        If Not IsNull(!Data) Then actData.Text = !Data
                        If Not IsNull(!TotalItens) Then txtTotalItens.Text = Format(!TotalItens, cMaskCurrency)
                        If Not IsNull(!ValorDesconto) Then txtTotalDesconto.Text = Format(!ValorDesconto, cMaskCurrency)
                        If Not IsNull(!TotalPedido) Then TxtTotalPedido.Text = Format(!TotalPedido, cMaskCurrency)
                        
                        CboCliente.id = !ID_Cliente

               S_Message "Carregando os Itens."
                        
                        Set cmdItem.ActiveConnection = CnnConexao
                            cmdItem.CommandText = "SP_VendasPedidosBalcaoItens"
                        Set rstItem = cmdItem.Execute(, txtIDVendasPedido.Text, adCmdStoredProc)
                        With rstItem
                            
                             If .RecordCount > 0 Then
                                STitleOrcamento .RecordCount
                                Do While Not .EOF
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 0) = !ID_Produto
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 4) = IIf(IsNull(!quantidade), 0, !quantidade)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 5) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 6) = Format(IIf(IsNull(!ValorDesconto), 0, !ValorDesconto), cMaskCurrency)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 7) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                                         MSHFlexGrid.TextMatrix(MSHFlexGrid.Rows - 1, 8) = !PedidoBalcaoItem
                                         MSHFlexGrid.AddItem vbNullString
                                         .MoveNext
                                Loop
                             Else
                             End If
                        End With
                        SCalculoTotalNaGrade
        End With

GoSToLoad:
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


Private Sub SToLoadAlteracao(argID As Long)
        On Error GoTo errGoSToLoadAlteracao

        Set rstPedidosBalcao = CreateObject("ADODB.RecordSet")
        Set rstPedidosBalcao.ActiveConnection = CnnConexao
        rstPedidosBalcao.Open SqlViewVendas, , adOpenKeyset, adCmdTable

       txtAutomatico.Text = argID

GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoadAlteracao:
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


Private Sub sImprimirCupom()
        If txtIDVendasPedido.Text = "" Then Exit Sub
   
       On Error GoTo errImprimirCupom
       sRegistraLogErros 0, "ImprimirCupom", "ImprimirCupom"
        Dim XspaceTotal As Integer
        Dim XspaceUnitario As Integer
        Dim Item As Integer
        
        SDadosEmpresa
        
        
        Printer.Print EmpresaFantasia
        Printer.Print
        Printer.Print
        Printer.Print EnderecoEmpresa + ", " + NumeroEmpresa + "  -  " + BairroEmpresa
        Printer.Print Tab(15); CidadeEmpresa + "   -  " + EstadoEmpresa
        Printer.Print "CNPJ: " & EmpresaCNPJ & Space(6) & "   I.E.: " & IEEmpresa
        Printer.Print CStr(Date) & Space(45) & time
        Printer.Print Tab(14); "ORÇAMENTO";
        Printer.Print
        Printer.Print "Item Produto                             Quant.    Unitario  Desconto  Total"
        Printer.Print String(84, "-")
        Printer.Print
            
        Item = 1
        Set cmdItem.ActiveConnection = CnnConexao
            cmdItem.CommandText = "SP_VendasPedidosBalcaoItens"
        Set rstItem = cmdItem.Execute(, txtIDVendasPedido, adCmdStoredProc)
        With rstItem
             If .RecordCount > 0 Then .MoveFirst
             Do While Not .EOF
                       sRegistraLogErros 0, "Imprimindo Produto " & Left(!Descricao, 21), "ImprimirCupom"
       
                     If !ValorUnitario >= 100 Then XspaceTotal = 52: XspaceUnitario = 43
                     If !ValorUnitario < 100 Then XspaceTotal = 53: XspaceUnitario = 45
                     If !ValorUnitario < 10 Then XspaceTotal = 54: XspaceUnitario = 46
                     Printer.Print Tab(0); F_Zero(Str(Item), 2);
                     Printer.Print Tab(4); Left(!Descricao, 21);
                     Printer.Print Tab(35); Format(!quantidade, "##0.000");
                     Printer.Print Tab(XspaceUnitario); Format(!ValorUnitario, "#,##0.00");
                     Printer.Print Tab(XspaceUnitario + 12); Format(!ValorDesconto, "#,##0.00");
                     Printer.Print Tab(XspaceTotal); Format(!ValorTotal, "#,##0.00")
                     .MoveNext
                     Item = Item + 1
            Loop
             
        End With
        sRegistraLogErros 0, "Valores Recebidos ", "ImprimirCupom"
        
          
        Printer.Print String(84, "-")
        Printer.Print Tab(33); "Valor da Venda : " & Right(Space(10) & Format(txtTotalItens.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 10)
        If txtTotalDesconto.Text > 0 Then
            Printer.Print Tab(33); "Valor Desconto : " & Right(Space(10) & Format(txtTotalDesconto.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 10)
            Printer.Print Tab(33); "Valor Liquido  : " & Right(Space(10) & Format(TxtTotalPedido.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 10)
            Printer.Print
        End If
        If txtValorRecebidoDinheiro.Text > 0 Then
            Printer.Print Tab(33); "Dinheiro       : " & Right(Space(12) & Format(txtValorRecebidoDinheiro.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 12)
        End If
        If txtValorRecebidoBoleto.Text > 0 Then
            Printer.Print Tab(33); "Boleto         : " & Right(Space(12) & Format(txtValorRecebidoBoleto.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 12)
        End If
        If txtValorRecebidoCartaoDebito.Text > 0 Then
            Printer.Print Tab(33); "Cartão Debito  : " & Right(Space(12) & Format(txtValorRecebidoCartaoDebito.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 12)
        End If
        If txtValorRecebidoCartaoCredito.Text > 0 Then
            Printer.Print Tab(33); "Cartão Credito : " & Right(Space(12) & Format(txtValorRecebidoCartaoCredito.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 12)
        End If
        If txtValorTroco.Text > 0 Then
             Printer.Print Tab(33); "Valor do Troco : " & Right(Space(12) & Format(txtValorTroco.Text, "###,##0.00; ###,##0.00;0;\n\u\l\o"), 12)
        End If
       
        Printer.Print String(84, "-")
      
        Printer.Print
        Printer.Print "Venda Nr.: " & txtIDVendasPedido
        Printer.Print "HIBRIDUS - HBS LOC"
        Printer.Print
        Printer.EndDoc
        sRegistraLogErros 0, "Finalizando a Impressão ", "ImprimirCupom"
        Exit Sub
        
errImprimirCupom:

End Sub

 
Private Sub SToSearchNumber()
    On Error GoTo ErrorSearchNumber
    
        Dim Busca As String
          
        Let Busca = InputBox("Informe o código do Pedido de Venda.", "Busca pelo Código do Pedido de Venda.")
        If Trim(Busca) <> vbNullString Then
           With rstPedidosBalcao
                If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_PedidoBalcao = " & Busca
                   If Not .EOF Then
                      SToLoad
                   Else
                      S_ErroBox "Nenhum Pedido de Venda foi encontrado com o código pedido.", _
                                "Refaça a busca ou chame o relatório e verifique se existe.", _
                                "Busca sem sucesso..."
                   End If
           End With
        Else
           S_ErroBox "Informação inadequada.", _
                     "O que foi informado não é código do Pedido de Venda.", _
                     "Busca cancelada..."
        End If
        
ErrorSearchNumber:
        S_EndOFMessage
End Sub
Private Sub SToSearch()
            
        With ToolsSensitiveSearchCadastros
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "PedidoBalcao"
              .Show
        End With
        S_EndOFMessage
End Sub
Private Sub SToExclude()
        On Error GoTo GoSToExclude

        Dim Flag As Boolean
        Dim MessageNow As String

        If Trim(txtIDVendasPedido.Text) = vbNullString Then
           S_ErroBox "Sem Pedido Balcão ativo...", _
                     "Para poder excluir é necessário que o Pedido Balcão esteja ativo em tela.", _
                     "Exclusão cancelada..."
           GoTo GoStoNoExclude
        End If
        If MsgBox("Deseja realmente Excluir este Pedido Balcão?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoStoNoExclude

        S_Message "Excluindo registro..."
                     If F_ExcludeRegister("Vendas_PedidosBalcao", txtIDVendasPedido.Text, "PedidoVendas") Then
                        If F_ExcludeRegister("Vendas_PedidosBalcaoItens", txtIDVendasPedido.Text, "PedidoVendas") Then
                           If F_ExcludeRegister("Vendas_PedidosBalcaoServicos", txtIDVendasPedido.Text, "PedidoVendas") Then
                              MsgBox "Exclusão do Pedido de Venda concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                              rstPedidosBalcao.Requery
                              SPosicionamento
                           Else
                              MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                           End If
                         Else
                            MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                         End If
                     Else
                        MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                     End If
                     
                     Exit Sub

GoSToExclude:
        MsgBox "Problemas na Exclusão do Pedido. Verificar se atualizou o estoque...", vbOKOnly, "Exclusão do Movimento"
GoStoNoExclude:
        S_EndOFMessage
End Sub
Private Sub SToSave()

        On Error GoTo errGoSToSave

        Dim IDPedidoVendas As Integer
        Dim AtualizaEstoque As String
        Dim BaixarItens As String
        Dim CountGrid As Integer
        Dim ExcluirItens As String
        Dim IncluirItens As String
        Dim Inclusao As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FVendas("Data") Then GoTo GoSToSave
                If Not FVendas("Cliente") Then GoTo GoSToSave
                If Not FVendas("Recebido") Then GoTo GoSToSave
                If Not FVendas("Grid") Then GoTo GoSToSave
                
                SCalculoTotalNaGrade
                
        S_Message "Gravando cabeça do Pedido de Venda..."
                            If Trim(txtIDVendasPedido.Text) = vbNullString Then
                             
                               Inclusao = True
                               CnnConexao.BeginTrans
            
                               Dim IncluirPedidoVendas As String
                                    IncluirPedidoVendas = "Insert INTO Vendas_PedidosBalcao " & _
                                                        "(Data,  ID_Cliente, TotalItens, ValorDesconto, TotalPedido, DataCadastro) " & _
                                                        "Values ('" & actData.Text & "', " & CboCliente.id & ", " & Replace(Replace(txtTotalItens, ".", ""), ",", ".") & _
                                                                ", " & Replace(Replace(txtTotalDesconto.Text, ".", ""), ",", ".") & ", " & Replace(Replace(TxtTotalPedido.Text, ".", ""), ",", ".") & ", '" & Date & "')"
                               CnnConexao.Execute (IncluirPedidoVendas)
            
                               IDPedidoVendas = CnnConexao.Execute("Select max(ID_PedidoBalcao) From Vendas_PedidosBalcao")(0).Value
                               txtIDVendasPedido.Text = IDPedidoVendas
                            Else
''                               If MsgBox("Deseja Alterar o Pedido Balcão?", _
''                                          vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
''                                          "Pedido de Alteração.") = vbNo Then
''                                  GoTo GoSToSave
''                               End If
                               Inclusao = False
                               IDPedidoVendas = txtIDVendasPedido.Text
                               CnnConexao.BeginTrans
            
                               Dim AlterarPedidoVendas As String
                                  
                                    AlterarPedidoVendas = "Update Vendas_PedidosBalcao " & _
                                                        "  ,Data = '" & actData.Text & "'" & _
                                                        "  ,ID_Cliente =" & CboCliente.id & _
                                                        "  ,TotalItens = " & Replace(Replace(txtTotalItens, ".", ""), ",", ".") & _
                                                        "  ,ValorDesconto = " & Replace(Replace(txtTotalDesconto, ".", ""), ",", ".") & _
                                                        "  ,TotalPedido = " & Replace(Replace(TxtTotalPedido.Text, ".", ""), ",", ".") & _
                                                        " Where Vendas_PedidosBalcao.ID_PedidoBalcao=" & Val(txtIDVendasPedido.Text)
                                                      
                               CnnConexao.Execute (AlterarPedidoVendas)
                            End If
            
                    S_Message "Gravando itens..."
                                 
                                Let ExcluirItens = "Delete From Vendas_PedidosBalcaoItens Where ID_PedidoBalcao=" & txtIDVendasPedido.Text
                                CnnConexao.Execute (ExcluirItens)
                                
                                 For CountGrid = 1 To MSHFlexGrid.Rows - 1
                                    If MSHFlexGrid.TextMatrix(CountGrid, 1) <> vbNullString Then
                                       Let IncluirItens = "Insert Into Vendas_PedidosBalcaoItens (ID_Empresa, ID_PedidoBalcao, ID_Produto, Codigo, Descricao, UnidadeMedida, Quantidade, ValorUnitario, ValorDesconto, ValorTotal, DataCadastro) " & _
                                                         "Values " & _
                                                         "(" & EmpresaID & ", " & txtIDVendasPedido.Text & ", " & MSHFlexGrid.TextMatrix(CountGrid, 0) & ", '" & MSHFlexGrid.TextMatrix(CountGrid, 1) & "', '" & MSHFlexGrid.TextMatrix(CountGrid, 2) & "', '" & MSHFlexGrid.TextMatrix(CountGrid, 3) & "', " & CDbl(MSHFlexGrid.TextMatrix(CountGrid, 4)) & ", " & Replace(Replace(MSHFlexGrid.TextMatrix(CountGrid, 5), ".", ""), ",", ".") & ", " & Replace(Replace(CDbl(MSHFlexGrid.TextMatrix(CountGrid, 6)), ".", ""), ",", ".") & ", " & Replace(Replace(CDbl(MSHFlexGrid.TextMatrix(CountGrid, 7)), ".", ""), ",", ".") & ",'" & Date & "')"
                                       CnnConexao.Execute (IncluirItens)
                                    End If
                                Next
                                
                                txtIDVendasPedido.Text = IDPedidoVendas
                               
            
        CnnConexao.CommitTrans
      
        'MsgBox "Orçamento Gravado!", vbExclamation, "Gravado com Sucesso."
        If MsgBox("Orçamento Gravado! Imprimir?", _
                   vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                   "Imprimir Pedido.") = vbNo Then
                                  
        Else
                sImprimirCupom
        End If
        FrameFinalizar.Visible = False
        'SToLoadAlteracao txtIDVendasPedido.Text
        SToNew
        Exit Sub

GoSToSave:
         S_EndOFMessage
         Exit Sub

errGoSToSave:
        CnnConexao.RollbackTrans
        MsgBox "Falha na gravação de uma das partes que compõem o Orçamento!", vbExclamation, "Falha na gravação."
        S_EndOFMessage
End Sub
Private Sub SToNew()
        On Error GoTo errGoSToNew

        S_Message "Limpando campos para novas entradas..."
                 Dim Controles As Control

                 For Each Controles In Me.Controls
                     If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                     If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
                 Next
                 SClientePadrao
                 txtIDVendasPedido.Text = ""
                 TxtTotalPedido.Text = "0,00"
                 txtTotalDesconto.Text = "0,00"
                 txtValorRecebidoDinheiro.Text = "0,00"
                 txtValorRecebidoBoleto.Text = "0,00"
                 txtValorRecebidoCartaoCredito.Text = "0,00"
                 txtValorRecebidoCartaoDebito.Text = "0,00"
                 txtValorRecebido.Text = "0,00"

                 STitleOrcamento 4
                 actData.Text = Format(Date, cMaskDateFour)
                 WhereIm = False
                 
                 txtEquipamento.SetFocus
                 S_LockButton Me, True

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
Private Sub SClientePadrao()
        Dim rstClientePadrão As New ADODB.Recordset
        Dim sqlConsulta As String
       
        Let sqlConsulta = "Select ID_ClientePadraoPedidoBalcao From Vendas_ConfiguracaoFaturamento " & _
                           "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"

      Set rstClientePadrão = CreateObject("ADODB.RecordSet")
      Set rstClientePadrão.ActiveConnection = CnnConexao
          rstClientePadrão.Open sqlConsulta, , adOpenKeyset, adCmdTable

      With rstClientePadrão
           If .RecordCount > 0 Then
              .MoveLast: .MoveFirst
              CboCliente.id = IIf(IsNull(!ID_ClientePadraoPedidoBalcao), 0, !ID_ClientePadraoPedidoBalcao)
              .Update
              .Requery
              
           End If
       End With
       rstClientePadrão.Close


End Sub
Private Sub SToExit()
        Unload Me
End Sub

Private Sub SPosicionamento()
         On Error Resume Next

          With rstPedidosBalcao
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




Private Sub STitleOrcamento(Itens As Integer)
        With MSHFlexGrid
             .Clear: .Rows = 2: .Cols = 9: .Row = 0
             .Col = 0: .Text = vbNullString: .ColWidth(0) = 0
             .Col = 1: .Text = "Codigo":   .ColWidth(1) = 2000: .ColAlignment(1) = flexAlignLeftCenter
             .Col = 2: .Text = "Descrição":   .ColWidth(2) = 5890: .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .Text = "Unid": .ColWidth(3) = 750: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Qtde.": .ColWidth(4) = 850: .ColAlignment(4) = flexAlignRightCenter
             .Col = 5: .Text = "Vr. Unitário": .ColWidth(5) = 1350: .ColAlignment(5) = flexAlignRightCenter
             .Col = 6: .Text = "Vr. Desconto": .ColWidth(6) = 1350: .ColAlignment(6) = flexAlignRightCenter
             .Col = 7: .Text = "Vr. Total": .ColWidth(7) = 1350: .ColAlignment(7) = flexAlignRightCenter
             .Col = 8: .Text = vbNullString: .ColWidth(8) = 0
        End With
End Sub

Private Sub SCombos()
    S_Message "Carregando Combo de Clientes..."
        Dim rstClientes As New ADODB.Recordset
        Dim cmdClientes As New ADODB.Command

        Set cmdClientes.ActiveConnection = CnnConexao
            cmdClientes.CommandText = "Pesquisa_Clientes"
        Set rstClientes = cmdClientes.Execute(, , adCmdStoredProc)
        With rstClientes
             If .RecordCount > 0 Then
                .MoveFirst
                CboCliente.DataArray = .GetRows(.RecordCount)
             End If
             .Close
        End With
        Set cmdClientes = Nothing
        Set rstClientes = Nothing
End Sub

Private Sub ActData_Change()
        S_LockButton Me, True
End Sub

Private Sub actData_GotFocus()
        With actData
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actData_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEquipamento.SetFocus
End Sub

Private Sub actData_LostFocus()
        actData.BackColor = IniColorLostFocus
End Sub

Private Sub butTable_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Equipamentos"
                .Show
        End With
End Sub

Private Sub cboCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actData.SetFocus
                   
End Sub


Private Sub CmdAcessorios_Click(Index As Integer)

End Sub

Private Sub CMDGravar_Click()
        SIncluirEquipamento
End Sub

Private Sub CMDRemover_Click()

End Sub

Private Sub cmdSearch_Click(Index As Integer)
        WhereIm = True
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            .PassVarWhoField = "Produtos"
            .Show
        End With
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF3: mcroundbuttonMenu_Click (7)
               Case vbKeyF4: sImprimirCupom
               Case vbKeyF5
                    If Shift = 1 Then
                       SToSearchNumber
                    Else
                       SToSearch
                    End If
                   
               Case vbKeyF6: SToExclude
               Case vbKeyF8: SToSave
               Case vbKeyF9: FrameFinalizar.Visible = False: txtEquipamento.SetFocus
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()

        On Error GoTo errGoForm_Load

        Let VersaoWin = "Pedido Balcão"

        S_Message "Acionando Formulário de Orçamentos..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  txtIDVendasPedido.BackColor = RGB(192, 223, 239)
                  TxtTotalPedido.BackColor = RGB(192, 223, 239)
                  S_BackColor Me
                  Me.Top = 60
                  Show
                  TxtTotalPedido.BackColor = RGB(255, 215, 0)

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_PedidosBalcao") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlViewVendas = "Select * from Vendas_PedidosBalcao " & _
                                      "Where Vendas_PedidosBalcao.FlagExclusao=False " & _
                                      " Order By Vendas_PedidosBalcao.Data, Vendas_PedidosBalcao.ID_PedidoBalcao"
                
        S_Message "Abrindo o arquivo de Vendas..."
                  Set rstPedidosBalcao = CreateObject("ADODB.RecordSet")
                  Set rstPedidosBalcao.ActiveConnection = CnnConexao
                  rstPedidosBalcao.Open SqlViewVendas, , adOpenKeyset, adCmdTable


        S_Message "Configuração local..."
                  S_LockButton Me, True

        S_Message "Carregar combos"
                  SCombos
                  STitleOrcamento 4
                  WhereIm = False
                  SToNew
                  StoNewEquipamentos
                  actData.Text = Format(Date, cMaskDateFour)
                  txtEquipamento.SetFocus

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
        On Error Resume Next
        rstPedidosBalcao.Close
        Set rstPedidosBalcao = Nothing

End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim AtualizaFinanceiro As Boolean
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)

        Select Case Index
               Case 9: FrameFinalizar.Visible = False
               Case 8: SToSave
               Case 7
                        If Not FVendas("Data") Then GoTo GoSToSave
                        If Not FVendas("Cliente") Then GoTo GoSToSave
                        If Not FVendas("Grid") Then GoTo GoSToSave
                        If TxtTotalPedido.Text = 0 Then Exit Sub
                         
                        FrameFinalizar.Visible = True: FrameFinalizar.Top = -120
                        TotalVenda.Caption = Format(TxtTotalPedido.Text, cMaskCurrency)
                        txtValorRecebidoDinheiro.SetFocus
               Case 6: SToExit
               Case 5: SToNew
               Case 4: SToSave
               Case 3: SToExclude
               Case 2: SToSearch
               Case 1: sImprimirCupom
        End Select
GoSToSave:
       S_EndOFMessage
End Sub


Private Sub MSHFlexGrid_Click()
        S_ToMarkActiveCell MSHFlexGrid.Col, MSHFlexGrid.Row, MSHFlexGrid
End Sub

Private Sub MSHFlexGrid_DblClick()
        SExcluidoItem
End Sub

Private Sub MSHFlexGrid_GotFocus()
        S_LockButton Me, True
        WhereIm = True
End Sub

Private Sub MSHFlexGrid_KeyUp(KeyCode As Integer, Shift As Integer)
          KeyCode = Asc(UCase(Chr(KeyCode)))

          Select Case KeyCode
                   Case vbKeyDelete
                        SExcluidoItem
                        MSHFlexGrid.SetFocus
          End Select
End Sub


Private Sub txtAutomatico_Change()

        If txtAutomatico.Text <> "" Then
               If rstPedidosBalcao.RecordCount > 0 Then rstPedidosBalcao.MoveFirst
               rstPedidosBalcao.Find "ID_PedidoBalcao = " & txtAutomatico.Text
               If Not rstPedidosBalcao.EOF Then
                    SToLoad
               Else
                    SToNew
               End If
        End If
End Sub

Private Sub txtIDVendasPedido_GotFocus()
        With txtIDVendasPedido
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtIDVendasPedido_KeyPress(KeyAscii As Integer)
        Dim OldCodigo As String
        If KeyAscii = vbKeyReturn Then
           If txtIDVendasPedido.Text = vbNullString Then
               txtIDVendasPedido.SetFocus
           Else
               OldCodigo = txtIDVendasPedido.Text
               If rstPedidosBalcao.RecordCount > 0 Then rstPedidosBalcao.MoveFirst
               rstPedidosBalcao.Find "ID_PedidoBalcao = " & txtIDVendasPedido.Text
               If Not rstPedidosBalcao.EOF Then
                    SToLoad
               Else
                    SToNew
                    txtIDVendasPedido.Text = OldCodigo
               End If
               actData.SetFocus
           End If
        End If
End Sub

Private Sub txtIDVendasPedido_LostFocus()
        txtIDVendasPedido.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalDesconto_GotFocus()
         With txtTotalDesconto
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalDesconto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              SToSave
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtTotalDesconto_LostFocus()
         txtTotalDesconto.BackColor = IniColorLostFocus
End Sub

Private Sub txtEquipamento_GotFocus()
        With txtEquipamento
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = True
End Sub

Private Sub txtEquipamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn And txtEquipamento.Text <> "" Then
               SDadosEquipamento
               If txtDescricao.Text <> "" Then
                   txtQuantidade.SetFocus
               Else
                   txtEquipamento.SetFocus
               End If
        End If
End Sub

Private Sub txtEquipamento_LostFocus()
        txtEquipamento.BackColor = IniColorLostFocus
End Sub


Private Sub TxtQuantidade_GotFocus()
        With txtQuantidade
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtQuantidade.Text = "" Then txtQuantidade.Text = 1
              txtValorUnitario.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtQuantidade_LostFocus()
        txtQuantidade.BackColor = IniColorLostFocus
End Sub


Private Sub txtValorDesconto_GotFocus()
        With txtValorDesconto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDesconto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
              txtValorTotal.Text = Format((txtQuantidade.Text * txtValorUnitario.Text) - txtValorDesconto.Text, cMaskCurrency)
              CMDGravar.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorDesconto_LostFocus()
        txtValorDesconto.BackColor = IniColorLostFocus
        If txtValorDesconto.Text = vbNullString Then txtValorDesconto.Text = "0,00"
End Sub


Private Sub txtValorRecebidoBoleto_GotFocus()
        With txtValorRecebidoBoleto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorRecebidoBoleto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If CDbl(txtValorRecebidoBoleto) > 0 Then mcroundbuttonMenu(29).Enabled = True
             mcroundbuttonMenu(8).SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorRecebidoBoleto_LostFocus()
        txtValorRecebidoBoleto.BackColor = IniColorLostFocus
        If txtValorRecebidoBoleto.Text = vbNullString Then txtValorRecebidoBoleto.Text = "0,00"
        txtValorRecebidoBoleto.Text = Format(txtValorRecebidoBoleto.Text, cMaskCurrency)
        If CDbl(txtValorRecebidoBoleto.Text) <> 0 Then FValores
End Sub

Private Sub txtValorRecebidoCartaoDebito_GotFocus()
        With txtValorRecebidoCartaoDebito
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorRecebidoCartaoDebito_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtValorRecebidoCartaoCredito.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorRecebidoCartaoDebito_LostFocus()
        txtValorRecebidoCartaoDebito.BackColor = IniColorLostFocus
        If txtValorRecebidoCartaoDebito.Text = vbNullString Then txtValorRecebidoCartaoDebito.Text = "0,00"
        txtValorRecebidoCartaoDebito.Text = Format(txtValorRecebidoCartaoDebito.Text, cMaskCurrency)
        If CDbl(txtValorRecebidoCartaoDebito.Text) <> 0 Then FValores
End Sub

Private Sub txtValorRecebidoCartaoCredito_GotFocus()
        With txtValorRecebidoCartaoCredito
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorRecebidoCartaoCredito_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtValorRecebidoBoleto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorRecebidoCartaoCredito_LostFocus()
        txtValorRecebidoCartaoCredito.BackColor = IniColorLostFocus
        If txtValorRecebidoCartaoCredito.Text = vbNullString Then txtValorRecebidoCartaoCredito.Text = "0,00"
        txtValorRecebidoCartaoCredito.Text = Format(txtValorRecebidoCartaoCredito.Text, cMaskCurrency)
        If CDbl(txtValorRecebidoCartaoCredito.Text) <> 0 Then FValores
End Sub
Private Sub txtValorRecebidoDinheiro_GotFocus()
        With txtValorRecebidoDinheiro
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorRecebidoDinheiro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtValorRecebidoCartaoDebito.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorRecebidoDinheiro_LostFocus()
         txtValorRecebidoDinheiro.BackColor = IniColorLostFocus
        If txtValorRecebidoDinheiro.Text = vbNullString Then txtValorRecebidoDinheiro.Text = "0,00"
        txtValorRecebidoDinheiro.Text = Format(txtValorRecebidoDinheiro.Text, cMaskCurrency)
        If CDbl(txtValorRecebidoDinheiro.Text) <> 0 Then FValores
End Sub


Private Sub txtValorUnitario_GotFocus()
        With txtValorUnitario
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitario_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtValorDesconto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitario_LostFocus()
         txtValorUnitario.BackColor = IniColorLostFocus
         If txtValorUnitario.Text = vbNullString Then txtValorUnitario.Text = "0,00"
         txtValorUnitario.Text = Format(txtValorUnitario.Text, cMaskCurrency)
         If txtValorDesconto.Text = "" Then txtValorDesconto.Text = 0
         txtValorTotal.Text = Format((txtQuantidade.Text * txtValorUnitario.Text) - txtValorDesconto.Text, cMaskCurrency)
        
End Sub
