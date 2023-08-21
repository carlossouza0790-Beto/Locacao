VERSION 5.00
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form CadastroPecas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Peças"
   ClientHeight    =   7545
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12960
   Icon            =   "Cadastro_Pecas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7545
   ScaleWidth      =   12960
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   11520
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   19
      Top             =   240
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   20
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
         Picture         =   "Cadastro_Pecas.frx":0C9A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   21
         ToolTipText     =   "Ir para o último registro."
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
         Picture         =   "Cadastro_Pecas.frx":0E72
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Imprimir   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":107B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   23
         ToolTipText     =   "Pesquisa"
         Top             =   1920
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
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
         Picture         =   "Cadastro_Pecas.frx":1278
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   24
         ToolTipText     =   "Exclusão do Fornecedor."
         Top             =   2640
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Excluir      "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":1481
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   25
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Gravar     "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":1668
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   26
         ToolTipText     =   "Incluir um novo Cliente."
         Top             =   4080
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Novo       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":17F3
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   27
         ToolTipText     =   "Borracha - Limpa campos da Tela"
         Top             =   4080
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Limpar"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":198D
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   28
         ToolTipText     =   "Ir para o primeiro registro."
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
         Picture         =   "Cadastro_Pecas.frx":1DDF
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   29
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
         Picture         =   "Cadastro_Pecas.frx":1FEB
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   10
         Left            =   0
         TabIndex        =   30
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1296
         Caption         =   "Sair          "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Cadastro_Pecas.frx":21C5
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FramePeça 
      Caption         =   "Peças:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   6735
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11295
      Begin VB.TextBox txtCodigoFabricante 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2280
         MaxLength       =   90
         TabIndex        =   63
         ToolTipText     =   "Informe Codigo do Fabricante"
         Top             =   1440
         Width           =   2055
      End
      Begin VB.Frame Frame1 
         Caption         =   "Impostos"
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
         Height          =   1575
         Left            =   480
         TabIndex        =   47
         Top             =   1800
         Width           =   10575
         Begin VB.TextBox txtICMS 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   5025
            MaxLength       =   10
            TabIndex        =   60
            ToolTipText     =   "Informe Aliquota do ICMS"
            Top             =   360
            Width           =   1560
         End
         Begin VB.TextBox txtIPI 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8700
            MaxLength       =   10
            TabIndex        =   59
            ToolTipText     =   "Informe Aliquota do IPI"
            Top             =   360
            Width           =   1680
         End
         Begin VB.TextBox txtPesoBruto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   5040
            MaxLength       =   6
            TabIndex        =   52
            ToolTipText     =   "Informe o Peso Bruto"
            Top             =   960
            Width           =   1560
         End
         Begin VB.CommandButton butTable 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0C0C0&
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   51
            ToolTipText     =   "Pesquisa Tabela de NCM"
            Top             =   960
            Width           =   375
         End
         Begin VB.TextBox txtNCM 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   50
            ToolTipText     =   "Informe o NCM"
            Top             =   960
            Width           =   1575
         End
         Begin VB.TextBox txtPesoLiquido 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8760
            MaxLength       =   10
            TabIndex        =   49
            ToolTipText     =   "Informe o Peso Liquido"
            Top             =   960
            Width           =   1575
         End
         Begin VB.TextBox txtCST 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   48
            ToolTipText     =   "Informe a CST"
            Top             =   360
            Width           =   1560
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "ICMS:"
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
            Left            =   4320
            TabIndex        =   62
            Top             =   360
            Width           =   600
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "IPI:"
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
            Index           =   26
            Left            =   8280
            TabIndex        =   61
            Top             =   360
            Width           =   360
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Bruto:"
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
            Index           =   28
            Left            =   3780
            TabIndex        =   56
            Top             =   960
            Width           =   1155
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "NCM:"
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
            Index           =   20
            Left            =   840
            TabIndex        =   55
            Top             =   960
            Width           =   525
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Peso Liquido:"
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
            Index           =   16
            Left            =   7425
            TabIndex        =   54
            Top             =   960
            Width           =   1305
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "CST:"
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
            Index           =   25
            Left            =   840
            TabIndex        =   53
            Top             =   360
            Width           =   495
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Dados da Última Compra"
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
         Height          =   1335
         Left            =   480
         TabIndex        =   34
         Top             =   3600
         Width           =   10575
         Begin VB.TextBox txtUltimaCompra 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   44
            ToolTipText     =   "Data da Ultima Compra."
            Top             =   600
            Width           =   1935
         End
         Begin VB.TextBox txtUltimoFornecedor 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   90
            TabIndex        =   43
            ToolTipText     =   "Ultimo Fornecedor da Peça"
            Top             =   240
            Width           =   5295
         End
         Begin VB.TextBox TxtFator 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8880
            MaxLength       =   10
            TabIndex        =   38
            ToolTipText     =   "Informe o Fator de preço"
            Top             =   600
            Width           =   1455
         End
         Begin VB.TextBox TxtPrecoCusto 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8880
            MaxLength       =   10
            TabIndex        =   37
            ToolTipText     =   "Informe o Custo da Peça"
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox TxtPrecoVenda 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8880
            MaxLength       =   10
            TabIndex        =   36
            ToolTipText     =   "Informe o Preço de Venda"
            Top             =   960
            Width           =   1455
         End
         Begin VB.TextBox txtUltimoPrecoCompra 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00808080&
            Height          =   300
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   35
            ToolTipText     =   "Preço da Ultima Compra."
            Top             =   960
            Width           =   1935
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor de Venda:"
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
            Left            =   7200
            TabIndex        =   46
            Top             =   960
            Width           =   1590
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Preço de Custo:"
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
            Left            =   7080
            TabIndex        =   45
            Top             =   240
            Width           =   1605
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fornecedor :"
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
            Left            =   375
            TabIndex        =   42
            Top             =   240
            Width           =   1275
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Data :"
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
            Index           =   13
            Left            =   1020
            TabIndex        =   41
            Top             =   600
            Width           =   630
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fator:"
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
            Left            =   8130
            TabIndex        =   40
            Top             =   600
            Width           =   615
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Pr. de Compra :"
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
            Left            =   90
            TabIndex        =   39
            Top             =   960
            Width           =   1560
         End
      End
      Begin VB.TextBox txtLocalizacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   6360
         MaxLength       =   90
         TabIndex        =   32
         ToolTipText     =   "Informe a Localização do produto."
         Top             =   1440
         Width           =   2655
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   18
         ToolTipText     =   "Informe Codigo Interno da Peça"
         Top             =   480
         Width           =   2295
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   1920
         MaxLength       =   5555
         MultiLine       =   -1  'True
         TabIndex        =   14
         Top             =   6360
         Width           =   9135
      End
      Begin VB.Frame FrameProduto 
         Caption         =   "Posição de Estoque"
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
         Height          =   975
         Index           =   4
         Left            =   480
         TabIndex        =   4
         Top             =   5160
         Width           =   10575
         Begin VB.TextBox txtEstoqueInicial 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   120
            MaxLength       =   10
            TabIndex        =   65
            ToolTipText     =   "Saldo Inicial"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtEntradas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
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
            Left            =   2160
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   8
            Text            =   "0"
            ToolTipText     =   "Entradas da Peça"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtSaidas 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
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
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   7
            Text            =   "0"
            ToolTipText     =   "Saidas  da Peça"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtEstoqueAtual 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00C0FFFF&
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
            Left            =   6600
            Locked          =   -1  'True
            MaxLength       =   10
            TabIndex        =   6
            Text            =   "0"
            ToolTipText     =   "Estoque Disponivel  da Peça"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtMinimo 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8640
            MaxLength       =   10
            TabIndex        =   5
            ToolTipText     =   "Informe o Estoque Minimo do produto."
            Top             =   480
            Width           =   1215
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Saida"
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
            Left            =   4440
            TabIndex        =   13
            Top             =   240
            Width           =   540
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Entrada"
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
            Left            =   2160
            TabIndex        =   12
            Top             =   240
            Width           =   765
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Inicial"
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
            TabIndex        =   11
            Top             =   240
            Width           =   570
         End
         Begin VB.Label labProduto 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Atual"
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
            Left            =   6600
            TabIndex        =   10
            Top             =   240
            Width           =   510
         End
         Begin VB.Label labProduto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Mínimo"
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
            Left            =   8655
            TabIndex        =   9
            Top             =   240
            Width           =   660
         End
      End
      Begin VB.TextBox txtIDPeca 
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
         TabIndex        =   3
         Top             =   480
         Visible         =   0   'False
         Width           =   735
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
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox TxtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2280
         MaxLength       =   90
         TabIndex        =   1
         ToolTipText     =   "Informe a Descrição da Peça"
         Top             =   960
         Width           =   6735
      End
      Begin SimpleCombo.Combo cmbUnidade 
         Height          =   315
         Left            =   10215
         TabIndex        =   57
         ToolTipText     =   "Informe a unidade de medida."
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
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
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Cod. Fabricante:"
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
         Index           =   8
         Left            =   525
         TabIndex        =   64
         Top             =   1440
         Width           =   1665
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade:"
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
         Left            =   9240
         TabIndex        =   58
         Top             =   960
         Width           =   870
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Localização:"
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
         Left            =   5100
         TabIndex        =   33
         Top             =   1440
         Width           =   1230
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Observações:"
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
         Left            =   480
         TabIndex        =   17
         Top             =   6360
         Width           =   1365
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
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
         ForeColor       =   &H00404040&
         Height          =   240
         Index           =   2
         Left            =   1350
         TabIndex        =   16
         Top             =   480
         Width           =   825
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Left            =   1125
         TabIndex        =   15
         Top             =   960
         Width           =   1050
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10920
      TabIndex        =   31
      Top             =   6960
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
      Picture         =   "Cadastro_Pecas.frx":23B9
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   120
      Picture         =   "Cadastro_Pecas.frx":25A2
      Top             =   7080
      Width           =   5700
   End
End
Attribute VB_Name = "CadastroPecas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstPecas As New ADODB.Recordset
Dim Flag As Boolean
Private Sub SaldoEstoque()
         txtEstoqueAtual.Text = Val(txtEstoqueInicial.Text) + Val(txtEntradas.Text) - Val(txtSaidas.Text)
End Sub
Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "PECA_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "PECA_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "PECA_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "PECA_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "PECA_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "PECA_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "PECA_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "PECA_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "PECA_NEW")

End Function
Private Function FUltimoFornecedor(argID As Long)

        Dim rstUltimoFornecedor As New ADODB.Recordset
        Let SqlView = "Select Nome from Cadastro_Fornecedor where ID_Fornecedor = " & argID
            rstUltimoFornecedor.Open SqlView, CnnConexao, adOpenKeyset, adCmdTable
        With rstUltimoFornecedor
              If Not .EOF Then
                      FUltimoFornecedor = !Nome
              Else
                      FUltimoFornecedor = ""
              End If
               .Close
               Set rstUltimoFornecedor = Nothing
         End With
End Function
Private Function FPeca(argFields As String)
        
        Let Flag = True
        Select Case argFields
               Case "Descricao"
                    If txtDescricao.Text = vbNullString Then
                       S_ErroBox "Descrição não informada", _
                                 "Informe a descrição do Peça.", _
                                 "Validação de Dados."
                       Flag = False
                    End If
                    
               Case "Codigo"
                    If txtCodigo.Text = vbNullString Then
                       S_ErroBox "Código não informado", _
                                 "Informe o Código da Peça.", _
                                 "Validação de Dados."
                       Flag = False
                    End If
               Case "Unidade"
                   If cmbUnidade.id = 0 Then
                       S_ErroBox "Unidade de Medida não informada", _
                                 "Informe a Unidade de Medida.", _
                                 "Validação de Dados."
                       Flag = False
                    End If
               Case "NCM"
                    If Trim(txtNCM.Text) <> vbNullString Then
                            Dim rstNCM As New ADODB.Recordset
                            Dim cmdNCM As New ADODB.Command
                            
                            Set cmdNCM.ActiveConnection = CnnConexao
                                cmdNCM.CommandText = "SP_ReturnNCM"
                            Set rstNCM = cmdNCM.Execute(, txtNCM.Text, adCmdStoredProc)
                            With rstNCM
                                 If .RecordCount = 0 Then
                                        S_ErroBox "NCM não encontrado...", _
                                                  "Informe um NCM valido...", _
                                                  "Validação de Campos."
                                        Flag = False
                                 End If
                            End With
                     Else
                            Flag = True
                     End If
        End Select
        
        If Not Flag Then
           Select Case argFields
                  Case "Descricao": txtDescricao.SetFocus
                  Case "Codigo": txtCodigo.SetFocus
                  Case "Unidade": cmbUnidade.SetFocus
                  Case "NCM": txtNCM.SetFocus
                  Case "PesoLiquido":  txtPesoLiquido.SetFocus
                  Case "PesoBruto":  txtPesoBruto.SetFocus
           End Select
        End If
        
        FPeca = Flag
End Function

Private Sub SToLastRegister()
        F_NavigateRegister rstPecas, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstPecas, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstPecas, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstPecas, MOVE_FIRST, Me
        SToLoad
End Sub
               
Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Peças"
            .PassVarWhoOrder = "Codigo|Descricao"
            .PassVarWhoTitule = "Relatório de Peças"
            .PassVarWhoCheck = "Selecione aqui todos os Peças"
            .PassVarWhoSql = "Pesquisa_Pecas"
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Peça"
            .Show
        End With
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Peças"
                .Show
        End With
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo GoSTExclude
        If Trim(txtIDPeca.Text) = vbNullString Then
           S_ErroBox "Sem Peça ativa...", _
                     "Para poder excluir é necessário que o Peça esteja ativa em tela.", _
                     "Exclusão cancelada..."
           GoTo GoSTExclude
        End If
                        
        S_Message "Excluindo registro..."
        If MsgBox("Deseja realmente excluir esta Peça?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Exclusão...") = vbNo Then GoTo GoSTExclude
            
        If F_ExcludeRegister("Cadastro_Peças", txtIDPeca.Text, "Peça") Then
            MsgBox "Exclusão da Peça concluida com sucesso...", vbExclamation, "Exclusão de Registro"
            rstPecas.Requery
            SToNew
         Else
            MsgBox "Exclusão NÂO concluida.", vbExclamation, "Exclusão de Registro"
         End If

GoSTExclude:
            S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub


Private Sub SToSave()
       On Error GoTo errGoSToSave

    S_Message "Consistindo dos dados para gravação..."
            Dim IDPeça As Integer
            Dim FlagAll As Boolean
                
            If Not FPeca("Codigo") Then GoTo GoSToSave
            If Not FPeca("Descricao") Then GoTo GoSToSave
            If Not FPeca("PesoLiquido") Then GoTo GoSToSave
            If Not FPeca("PesoBruto") Then GoTo GoSToSave
            
            With rstPecas
                 If Trim(txtIDPeca.Text) = vbNullString Then
                    .AddNew
                 Else
                    If .RecordCount > 0 Then .MoveFirst
                       .Find "ID_Peça=" & txtIDPeca.Text
                       If Not .EOF Then
                          If MsgBox("Deseja alterar a Peça?", _
                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                             "Pedido de Alteração...") = vbNo Then
                             GoTo GoSToSave
                          End If
                       End If
                  End If
                  !ID_Empresa = EmpresaID
                  !Codigo = IIf(Trim(txtCodigo.Text) = vbNullString, vbNull, txtCodigo.Text)
                  !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                  !ID_Unidade = cmbUnidade.id
                  !CodigoFabricante = IIf(Trim(txtCodigoFabricante.Text) = vbNullString, Null, txtCodigoFabricante.Text)
                  !Localizacao = IIf(Trim(txtLocalizacao.Text) = vbNullString, Null, txtLocalizacao.Text)
                  !CST = IIf(Trim(txtCST.Text) = vbNullString, Null, txtCST.Text)
                  !ICMS = CDbl(IIf(Trim(txtICMS.Text) = vbNullString, "0", txtICMS.Text))
                  !IPI = CDbl(IIf(Trim(txtIPI.Text) = vbNullString, "0", txtIPI.Text))
                  !NCM = IIf(Trim(txtNCM.Text) = vbNullString, Null, txtNCM.Text)
                  !PesoLiquido = IIf(Trim(txtPesoLiquido.Text) = vbNullString, Null, CDbl(txtPesoLiquido.Text))
                  !PesoBruto = IIf(Trim(txtPesoBruto.Text) = vbNullString, Null, CDbl(txtPesoBruto.Text))
                  !PrecoCusto = CDbl(IIf(Trim(TxtPrecoCusto.Text) = vbNullString, "0", TxtPrecoCusto.Text))
                  !PrecoVenda = CDbl(IIf(Trim(TxtPrecoVenda.Text) = vbNullString, "0", TxtPrecoVenda.Text))
                  !Fator = CDbl(IIf(Trim(TxtFator.Text) = vbNullString, "0", TxtFator.Text))
                  !EstoqueMinimo = IIf(Trim(txtMinimo.Text) = vbNullString, Null, txtMinimo.Text)
                  !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                  !EstoqueInicial = IIf(Trim(txtEstoqueInicial.Text) = "", 0, CDbl(txtEstoqueInicial.Text))
                  If IsNull(!DataCadastro) Then !DataCadastro = Date
                  If Trim(txtIDPeca.Text) = vbNullString Then
                      !EstoqueEntrada = 0
                      !EstoqueSaida = 0
                  End If
                  .Update
                  If txtIDPeca.Text = vbNullString Then
                        .MoveLast
                        txtIDPeca.Text = !ID_Peça
                  End If
                  .Requery
            End With
            MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
            SPosicionamento
                        
GoSToSave:
         S_EndOFMessage
         Exit Sub

errGoSToSave:
        MsgBox "Falha na gravação do registro.Verifique os dados digitados.", vbExclamation, "Falha na gravação."
        S_EndOFMessage
End Sub

Private Sub SToLoad()
     
        On Error GoTo GoSToLoad
        SToNew
        
        With rstPecas
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
              
              txtIDPeca.Text = !ID_Peça
              If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
              If Not IsNull(!Descricao) Then txtDescricao.Text = !Descricao
              If Not IsNull(!CodigoFabricante) Then txtCodigoFabricante.Text = !CodigoFabricante
              If Not IsNull(!Localizacao) Then txtLocalizacao.Text = !Localizacao
              cmbUnidade.id = IIf(IsNull(!ID_Unidade), 0, !ID_Unidade)
              If Not IsNull(!CST) Then txtCST.Text = !CST
              If Not IsNull(!ICMS) Then txtICMS.Text = Format(!ICMS, cMaskCurrency)
              If Not IsNull(!IPI) Then txtIPI.Text = Format(!IPI, cMaskCurrency)
              If Not IsNull(!NCM) Then txtNCM.Text = !NCM
              If Not IsNull(!ID_UltimoFornecedor) Then txtUltimoFornecedor.Text = FUltimoFornecedor(!ID_UltimoFornecedor)
              If Not IsNull(!DataUltimaCompra) Then txtUltimaCompra.Text = !DataUltimaCompra
              If Not IsNull(!PrecoUltimaCompra) Then txtUltimoPrecoCompra.Text = Format(!PrecoUltimaCompra, cMaskCurrency)
              If Not IsNull(!PesoLiquido) Then txtPesoLiquido.Text = Format(!PesoLiquido, cMaskCurrencyTree)
              If Not IsNull(!PesoBruto) Then txtPesoBruto.Text = Format(!PesoBruto, cMaskCurrencyTree)
              If Not IsNull(!PrecoCusto) Then TxtPrecoCusto.Text = Format(!PrecoCusto, cMaskCurrency)
              If Not IsNull(!PrecoVenda) Then TxtPrecoVenda.Text = Format(!PrecoVenda, cMaskCurrency)
              If Not IsNull(!Fator) Then TxtFator.Text = Format(!Fator, cMaskCurrency)
              If Not IsNull(!EstoqueMinimo) Then txtMinimo.Text = !EstoqueMinimo
              If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
              If Not IsNull(!EstoqueInicial) Then txtEstoqueInicial.Text = !EstoqueInicial
              If Not IsNull(!EstoqueEntrada) Then txtEntradas.Text = !EstoqueEntrada
              If Not IsNull(!EstoqueSaida) Then txtSaidas.Text = !EstoqueSaida
              If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
              txtEstoqueInicial.Enabled = False
              txtEstoqueInicial.BackColor = RGB(192, 223, 239)
              txtEstoqueAtual.Text = Val(txtEstoqueInicial.Text) + Val(txtEntradas.Text) - Val(txtSaidas.Text)
        End With
        
GoSToLoad:
        S_EndOFMessage
End Sub
Private Sub SToNew()
        On Error GoTo errGoSToNew
        
        S_Message "Limpando campos para novas entradas..."
                 Dim Controles As Control
            
                 For Each Controles In Me.Controls
                     If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                     If TypeOf Controles Is Combo Then Controles.id = 0
                 Next
                 If txtIDPeca.Text = "" Then
                     txtEstoqueInicial.Enabled = True
                 Else
                      txtEstoqueInicial.Enabled = False
                 End If
                 cmbUnidade.id = 5
                 txtEstoqueInicial.Text = 0
                 TxtFator.Text = 0
                 TxtPrecoCusto.Text = 0
                 TxtPrecoVenda.Text = 0
                 txtICMS.Text = 0
                 txtIPI.Text = 0
                 txtPesoBruto.Text = 0
                 txtPesoLiquido.Text = 0
                 txtMinimo.Text = 0
                 txtCodigo.SetFocus
                 S_ShotCutKeyBaseboard rstPecas.AbsolutePosition, rstPecas.RecordCount, Me
errGoSToNew:
        S_EndOFMessage
End Sub
Private Sub SCombos()
                  
        S_Message "Carregando Unidade de Medida"
        Dim rstCombo As New ADODB.Recordset
        Dim cmdCombo As New ADODB.Command
        
        Set cmdCombo.ActiveConnection = CnnConexao
            cmdCombo.CommandText = "SPVendas_CboTabelaUnidadeDeMedidas"
        Set rstCombo = cmdCombo.Execute(, , adCmdStoredProc)
        With rstCombo
             If .RecordCount > 0 Then
                .MoveFirst
                cmbUnidade.DataArray = .GetRows(.RecordCount)
                cmbUnidade.id = 0
             End If
             .Close
             Set cmdCombo = Nothing
             Set rstCombo = Nothing
        End With
        S_EndOFMessage
End Sub

Private Sub SPosicionamento()
          On Error Resume Next
        
          With rstPecas
               '.Requery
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


Private Sub cmbUnidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCodigoFabricante.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
                   Case vbKeyF4: If F_Password(IDUsuario, "PECA_REPORT") Then SToReport
                   Case vbKeyF5: If F_Password(IDUsuario, "PECA_SEARCH") Then SToSearch
                   Case vbKeyF6: If Shift = 1 And F_Password(IDUsuario, "PECA_EXCLUDE") Then SToExclude
                   Case vbKeyF7: If F_Password(IDUsuario, "PECA_SAVE") Then SToSave
                   Case vbKeyF8: If F_Password(IDUsuario, "PECA_NEW") Then SToNew
                   Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "PECA_MOVEFIRST") Then SToNextRegister
                   Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "PECA_MOVEFIRST") Then SToPreviousRegister
                   Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "PECA_MOVEFIRST") Then SToFirstRegister
                   Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "PECA_MOVEFIRST") Then SToLastRegister
                   Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Peças..."
                 Let VersaoWin = "V1.0.0.3 - Cadastro de Peças"
                 S_CenterFormsSon HBSLoc, Me, 800
                 Me.Caption = VersaoWin
                 S_BackColor Me
                 txtEstoqueInicial.BackColor = RGB(192, 223, 239)
                 txtEntradas.BackColor = RGB(192, 223, 239)
                 txtSaidas.BackColor = RGB(192, 223, 239)
                 txtEstoqueAtual.BackColor = RGB(192, 223, 239)
                 Me.Top = 60
                Show
               
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Peças") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Peças " & _
                                       "Where FlagExclusao=False " & _
                                       "Order By Descricao"
                                       
        S_Message "Abrindo o arquivo de Peças..."
                  Set rstPecas = CreateObject("ADODB.RecordSet")
                  Set rstPecas.ActiveConnection = CnnConexao
                      rstPecas.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstPecas.AbsolutePosition, rstPecas.RecordCount, Me
        
        S_Message "Carregar combos"
                  SCombos
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento
                 'S_Senha
                  SToNew
                  txtCodigo.SetFocus
        
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no Banco de dados atual...", "Verificação de Tabelas..."
End Sub


Private Sub TxtCodigo_Change()
        Let VersaoWin = "Cadastro de Peças - Peça: " & txtCodigo.Text
        Me.Caption = VersaoWin
End Sub

Private Sub txtCodigo_GotFocus()
        With txtCodigo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If txtCodigo.Text <> vbNullString Then
                   With rstPecas
                        If .RecordCount > 0 Then .MoveFirst
                        .Find "Codigo ='" & txtCodigo.Text & "'"
                        If Not .EOF Then SToLoad
                   End With
                   txtDescricao.SetFocus
                End If
        End If
End Sub

Private Sub txtCodigo_LostFocus()
        txtCodigo.BackColor = IniColorLostFocus
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 10: SToExit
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

Private Sub SSTabPeças_Click(PreviousTab As Integer)
        Dim FlagNavegadores As Boolean
        
        'Navegadores
        mcroundbuttonMenu(0).Enabled = FlagNavegadores
        mcroundbuttonMenu(1).Enabled = FlagNavegadores
        mcroundbuttonMenu(2).Enabled = FlagNavegadores
        mcroundbuttonMenu(3).Enabled = FlagNavegadores
        mcroundbuttonMenu(7).Caption = "Gravar/Alterar"
        mcroundbuttonMenu(8).Enabled = FlagNavegadores
        
        S_EndOFMessage
End Sub


Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Peça..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   With rstPecas
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Peça=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                   End With
                End If
                        
        S_EndOFMessage
End Sub


Private Sub txtCodigoFabricante_GotFocus()
        With txtCodigoFabricante
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoFabricante_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtLocalizacao.SetFocus
End Sub

Private Sub txtCodigoFabricante_LostFocus()
        txtCodigoFabricante.BackColor = IniColorLostFocus
End Sub

Private Sub TxtCST_GotFocus()
        With txtCST
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtCST_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtICMS.SetFocus
End Sub

Private Sub TxtCST_LostFocus()
        txtCST.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cmbUnidade.SetFocus
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub


Private Sub txtEstoqueInicial_GotFocus()
        With txtEstoqueInicial
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstoqueInicial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtEstoqueInicial.Text = vbNullString Then txtEstoqueInicial.Text = "0"
             txtMinimo.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtEstoqueInicial_LostFocus()
        txtEstoqueInicial.BackColor = IniColorLostFocus
        SaldoEstoque
End Sub

Private Sub TxtFator_GotFocus()
        With TxtFator
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtFator_KeyPress(KeyAscii As Integer)
On Error Resume Next
        If KeyAscii = vbKeyReturn Then
             If TxtFator.Text = vbNullString Then TxtFator.Text = "0,000"
             TxtFator.Text = Format(TxtFator.Text, cMaskCurrencyTree)
             If TxtPrecoCusto.Text <> vbNullString Then TxtPrecoVenda.Text = Format(CDbl(TxtPrecoCusto.Text) * (1 + CDbl(TxtFator.Text)), cMaskCurrency)
             TxtPrecoVenda.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtFator_LostFocus()
        TxtFator.BackColor = IniColorLostFocus
End Sub

Private Sub txtICMS_GotFocus()
        With txtICMS
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               txtIPI.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtICMS_LostFocus()
        If txtICMS.Text = "" Then txtICMS.Text = 0
        txtICMS.Text = Format(txtICMS, cMaskCurrency)
        txtICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtIPI_GotFocus()
        With txtIPI
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtIPI_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               If txtIPI.Text = "" Then txtIPI.Text = 0
               txtIPI.Text = Format(txtIPI, cMaskCurrency)
               txtNCM.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtIPI_LostFocus()
         If txtIPI.Text = "" Then txtIPI.Text = 0
        txtIPI.BackColor = IniColorLostFocus
End Sub

Private Sub txtLocalizacao_GotFocus()
        With txtLocalizacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLocalizacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCST.SetFocus
End Sub

Private Sub txtLocalizacao_LostFocus()
        txtLocalizacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtMinimo_GotFocus()
        With txtMinimo
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtMinimo_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtObservacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 58 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtMinimo_LostFocus()
        txtMinimo.BackColor = IniColorLostFocus
End Sub

Private Sub TxtNCM_GotFocus()
        With txtNCM
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtNCM_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FPeca("NCM") Then txtPesoBruto.SetFocus
        End If
End Sub

Private Sub TxtNCM_LostFocus()
        txtNCM.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub



Private Sub txtPesoBruto_GotFocus()
        With txtPesoBruto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPesoBruto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             txtPesoLiquido.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtPesoBruto_LostFocus()
        With txtPesoBruto
             If .Text = "" Then .Text = 0
             .Text = Format(.Text, cMaskCurrencyTree)
             .BackColor = IniColorLostFocus
        End With
End Sub


Private Sub txtPesoLiquido_GotFocus()
        With txtPesoLiquido
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPesoLiquido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             TxtPrecoCusto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtPesoLiquido_LostFocus()
        With txtPesoLiquido
             If .Text = "" Then .Text = 0
             .Text = Format(.Text, cMaskCurrencyTree)
             .BackColor = IniColorLostFocus
        End With
End Sub

Private Sub TxtPrecoCusto_GotFocus()
        With TxtPrecoCusto
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtPrecoCusto_KeyPress(KeyAscii As Integer)
        On Error Resume Next
        If KeyAscii = vbKeyReturn Then
             TxtFator.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtPrecoCusto_LostFocus()
        With TxtPrecoCusto
             If .Text = vbNullString Then .Text = "0,00"
             .Text = Format(.Text, cMaskCurrency)
             .BackColor = IniColorLostFocus
        End With
End Sub

Private Sub TxtPrecoVenda_GotFocus()
        With TxtPrecoVenda
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtPrecoVenda_KeyPress(KeyAscii As Integer)
        On Error Resume Next
        If KeyAscii = vbKeyReturn Then
             txtMinimo.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub TxtPrecoVenda_LostFocus()
         With TxtPrecoVenda
             If .Text = vbNullString Then .Text = "0,00"
             .Text = Format(.Text, cMaskCurrency)
             .BackColor = IniColorLostFocus
        End With
End Sub
