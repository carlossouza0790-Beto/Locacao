VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form VendasProdutos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Equipamentos"
   ClientHeight    =   8655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   15630
   Icon            =   "Vendas_Produtos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8655
   ScaleWidth      =   15630
   Begin VB.Frame FrameReplicarPatrimonio 
      Height          =   8655
      Left            =   0
      TabIndex        =   67
      Top             =   8200
      Visible         =   0   'False
      Width           =   15615
      Begin VB.ComboBox ComboReplicar 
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
         Left            =   2565
         Style           =   2  'Dropdown List
         TabIndex        =   70
         Top             =   840
         Width           =   1095
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridReplicarPatrimonios 
         Height          =   7215
         Left            =   600
         TabIndex        =   69
         Top             =   1320
         Width           =   11775
         _ExtentX        =   20770
         _ExtentY        =   12726
         _Version        =   393216
         FixedCols       =   0
         BackColorBkg    =   -2147483643
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   10
         Left            =   12960
         TabIndex        =   72
         ToolTipText     =   "Gravar Patrimonios no Equipamento"
         Top             =   2280
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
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
         Picture         =   "Vendas_Produtos.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   11
         Left            =   12960
         TabIndex        =   73
         ToolTipText     =   "Sair de Replicar Equipamentos"
         Top             =   3240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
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
         Picture         =   "Vendas_Produtos.frx":0E25
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   12
         Left            =   12960
         TabIndex        =   74
         ToolTipText     =   "Limpar Grade de Patrimonios a replicar"
         Top             =   1320
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
         Caption         =   "Limpar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Produtos.frx":1019
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   13
         Left            =   3960
         TabIndex        =   79
         ToolTipText     =   "Confirma a quantida de Replicação"
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   873
         Caption         =   "Replicar       "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Produtos.frx":11A4
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin VB.Label lbl_Docmto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quantas vezes ?"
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
         Left            =   645
         TabIndex        =   71
         Top             =   840
         Width           =   1800
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Replicar Patrimônios"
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
         Height          =   435
         Index           =   25
         Left            =   4680
         TabIndex        =   68
         Top             =   240
         Width           =   4185
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7095
      Left            =   14160
      ScaleHeight     =   7095
      ScaleWidth      =   1335
      TabIndex        =   53
      Top             =   120
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   54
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
         Picture         =   "Vendas_Produtos.frx":1383
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   55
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
         Picture         =   "Vendas_Produtos.frx":155B
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   56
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
         Picture         =   "Vendas_Produtos.frx":1764
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   57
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
         Picture         =   "Vendas_Produtos.frx":1961
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   58
         ToolTipText     =   "Exclusão do Equipamento"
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
         Picture         =   "Vendas_Produtos.frx":1B6A
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   59
         ToolTipText     =   "Gravar ou Alterar um Equipamento"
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
         Picture         =   "Vendas_Produtos.frx":1D51
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   60
         ToolTipText     =   "Incluir um novo Equipamento"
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
         Picture         =   "Vendas_Produtos.frx":1EDC
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   61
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
         Picture         =   "Vendas_Produtos.frx":2076
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   62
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
         Picture         =   "Vendas_Produtos.frx":2282
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   63
         ToolTipText     =   "Sair do cadastro de Equipamentos"
         Top             =   5520
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Produtos.frx":245C
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   14
         Left            =   0
         TabIndex        =   80
         ToolTipText     =   "Copia o equipamento atual para cadastro"
         Top             =   4800
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   1085
         Caption         =   "Clonar    "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Vendas_Produtos.frx":2650
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin VB.CheckBox ChkRetornarParaManutencao 
      Caption         =   "Retornar para Manutenção"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8640
      TabIndex        =   36
      Top             =   3120
      Width           =   3135
   End
   Begin VB.Frame FrameProduto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000001&
      Height          =   8055
      Index           =   1
      Left            =   0
      TabIndex        =   0
      Top             =   -120
      Width           =   14055
      Begin VB.TextBox txtObservacao 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   780
         Left            =   2040
         MultiLine       =   -1  'True
         TabIndex        =   81
         ToolTipText     =   "Observação"
         Top             =   2400
         Width           =   9615
      End
      Begin VB.TextBox txtValorVendaBalcao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   12
         TabIndex        =   64
         ToolTipText     =   "Informe o valor de venda no Balcão"
         Top             =   2040
         Width           =   1695
      End
      Begin VB.TextBox txtNCM 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8520
         MaxLength       =   10
         TabIndex        =   20
         ToolTipText     =   "Informe o NCM"
         Top             =   1680
         Width           =   3135
      End
      Begin VB.TextBox txtDescricaoResumida 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   250
         TabIndex        =   19
         ToolTipText     =   "Informe a Descrição do Equipamento."
         Top             =   600
         Width           =   9615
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
         Left            =   240
         MaxLength       =   20
         TabIndex        =   18
         Top             =   1080
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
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
         MaxLength       =   50
         TabIndex        =   17
         ToolTipText     =   "Informe o código do Equipamento."
         Top             =   240
         Width           =   2175
      End
      Begin VB.TextBox txtPeso 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8520
         MaxLength       =   12
         TabIndex        =   16
         ToolTipText     =   "Informe o peso do Equipamento"
         Top             =   2040
         Width           =   3135
      End
      Begin VB.TextBox txtCST 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   2040
         MaxLength       =   10
         TabIndex        =   3
         ToolTipText     =   "Informe classificação fiscal"
         Top             =   1680
         Width           =   3255
      End
      Begin VB.CheckBox ChkControlarEstoque 
         Caption         =   "Controlar Estoque"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   375
         Left            =   2040
         TabIndex        =   2
         Top             =   3120
         Width           =   2295
      End
      Begin VB.TextBox txtIDProduto 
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
         Left            =   0
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   360
         Visible         =   0   'False
         Width           =   855
      End
      Begin TabDlg.SSTab SSTabEquipamentos 
         Height          =   4335
         Left            =   120
         TabIndex        =   4
         Top             =   3600
         Width           =   13815
         _ExtentX        =   24368
         _ExtentY        =   7646
         _Version        =   393216
         Tabs            =   4
         Tab             =   2
         TabsPerRow      =   4
         TabHeight       =   520
         ForeColor       =   8421504
         TabCaption(0)   =   "Valores Locação"
         TabPicture(0)   =   "Vendas_Produtos.frx":2853
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "FrameFaturamento(1)"
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Acessórios"
         TabPicture(1)   =   "Vendas_Produtos.frx":286F
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "FrameFaturamento(2)"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Patrimônio"
         TabPicture(2)   =   "Vendas_Produtos.frx":288B
         Tab(2).ControlEnabled=   -1  'True
         Tab(2).Control(0)=   "FrameFaturamento(0)"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Estoque"
         TabPicture(3)   =   "Vendas_Produtos.frx":28A7
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "FrameEquipamento(2)"
         Tab(3).ControlCount=   1
         Begin VB.Frame FrameEquipamento 
            Caption         =   "Posição de Estoque"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   3615
            Index           =   2
            Left            =   -74880
            TabIndex        =   83
            Top             =   420
            Width           =   13215
            Begin VB.TextBox txtEstoque 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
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
               Left            =   2760
               MaxLength       =   50
               TabIndex        =   87
               ToolTipText     =   "Informe o Estoque do Equipamento"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtDisponivel 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00C0E0FF&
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
               Left            =   7440
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   86
               ToolTipText     =   "Saldo Disponivel - Calculado Automaticamente"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtEmObras 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00C0E0FF&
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
               Left            =   4320
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   85
               ToolTipText     =   "Equipamentos em Obra - Calculado Automaticamente"
               Top             =   960
               Width           =   1215
            End
            Begin VB.TextBox txtEmManutencao 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00C0E0FF&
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
               Left            =   5880
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   84
               ToolTipText     =   "Equipamentos em Manutenção - Calculado automaticamente"
               Top             =   960
               Width           =   1215
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Estoque"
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
               Left            =   2760
               TabIndex        =   91
               Top             =   720
               Width           =   795
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Disponivel"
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
               Left            =   7440
               TabIndex        =   90
               Top             =   720
               Width           =   975
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Em Obras"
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
               Left            =   4320
               TabIndex        =   89
               Top             =   720
               Width           =   930
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Manutenção"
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
               Left            =   5880
               TabIndex        =   88
               Top             =   720
               Width           =   1215
            End
         End
         Begin VB.Frame FrameFaturamento 
            Caption         =   "Valores para Locação"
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
            Height          =   3495
            Index           =   1
            Left            =   -70920
            TabIndex        =   14
            Top             =   420
            Width           =   5415
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridValores 
               Height          =   3135
               Left            =   120
               TabIndex        =   15
               Top             =   240
               Width           =   5175
               _ExtentX        =   9128
               _ExtentY        =   5530
               _Version        =   393216
               FixedCols       =   0
               BackColorSel    =   4210752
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
         End
         Begin VB.Frame FrameFaturamento 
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
            Height          =   3855
            Index           =   0
            Left            =   120
            TabIndex        =   7
            Top             =   420
            Width           =   13575
            Begin VB.CommandButton CmdPatrimonios 
               BackColor       =   &H00FFC0C0&
               Caption         =   "Atualizar"
               Height          =   375
               Index           =   3
               Left            =   12600
               Style           =   1  'Graphical
               TabIndex        =   94
               ToolTipText     =   "Atualiza Valor de Reposição em todos os Patrimonios"
               Top             =   520
               Width           =   835
            End
            Begin VB.CommandButton cmdRefresh 
               Appearance      =   0  'Flat
               BackColor       =   &H00FF8080&
               Caption         =   "&Atualiza"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   390
               Left            =   9960
               MaskColor       =   &H00FF8080&
               TabIndex        =   92
               ToolTipText     =   "Atualiza a Grade com todos os Patrimônios do Equipamento"
               Top             =   3360
               Width           =   1155
            End
            Begin VB.CommandButton CmdPatrimonios 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFC0C0&
               Caption         =   "Replicar"
               Height          =   375
               Index           =   2
               Left            =   12600
               MaskColor       =   &H00FF0000&
               Style           =   1  'Graphical
               TabIndex        =   66
               Top             =   150
               Width           =   835
            End
            Begin VB.TextBox txtLinhaGridPatrimonio 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               DataField       =   "Cnpj"
               DataSource      =   "datCliente"
               Height          =   300
               Left            =   1320
               Locked          =   -1  'True
               MaxLength       =   20
               TabIndex        =   52
               Top             =   1560
               Visible         =   0   'False
               Width           =   375
            End
            Begin VB.TextBox txtPatrimonioAlugado 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   720
               MaxLength       =   10
               TabIndex        =   51
               Top             =   1560
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.TextBox txtIDPatrimonio 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   120
               MaxLength       =   10
               TabIndex        =   50
               Top             =   1560
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.CommandButton CmdPatrimonios 
               BackColor       =   &H00FFC0C0&
               Caption         =   "Remover"
               Height          =   375
               Index           =   1
               Left            =   11640
               Style           =   1  'Graphical
               TabIndex        =   49
               Top             =   520
               Width           =   835
            End
            Begin VB.CommandButton CmdPatrimonios 
               Appearance      =   0  'Flat
               BackColor       =   &H00FFC0C0&
               Caption         =   "Gravar"
               Height          =   375
               Index           =   0
               Left            =   11640
               MaskColor       =   &H00FF0000&
               Style           =   1  'Graphical
               TabIndex        =   48
               Top             =   150
               Width           =   835
            End
            Begin VB.TextBox txtSituacao 
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   9120
               MaxLength       =   30
               TabIndex        =   47
               ToolTipText     =   "Observação do Patrimônio"
               Top             =   480
               Width           =   2415
            End
            Begin VB.TextBox txtValorVenda 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   6000
               MaxLength       =   10
               TabIndex        =   45
               ToolTipText     =   "Informe o Valor de Reposição"
               Top             =   480
               Width           =   1335
            End
            Begin VB.TextBox txtValorCompra 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   4440
               MaxLength       =   10
               TabIndex        =   43
               ToolTipText     =   "Informe a Valor de Compra do Patrimônio"
               Top             =   480
               Width           =   1455
            End
            Begin VB.TextBox txtNotaFiscal 
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   3240
               MaxLength       =   30
               TabIndex        =   41
               Top             =   480
               Width           =   1095
            End
            Begin VB.TextBox txtPatrimonio 
               BackColor       =   &H00FFFFFF&
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   120
               MaxLength       =   10
               TabIndex        =   38
               ToolTipText     =   "Informe o Patrimônio"
               Top             =   480
               Width           =   1455
            End
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridPatrimonio 
               Height          =   2295
               Left            =   120
               TabIndex        =   8
               Top             =   960
               Width           =   12975
               _ExtentX        =   22886
               _ExtentY        =   4048
               _Version        =   393216
               FixedCols       =   0
               BackColorBkg    =   -2147483643
               AllowUserResizing=   1
               Appearance      =   0
               _NumberOfBands  =   1
               _Band(0).Cols   =   2
            End
            Begin rdActiveDate.ActiveDate actDataCompra 
               Height          =   315
               Left            =   1680
               TabIndex        =   40
               ToolTipText     =   "Informe a Data de Compra do Patrimônio"
               Top             =   480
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
            Begin SimpleCombo.Combo ComboDeposito 
               Height          =   315
               Left            =   7320
               TabIndex        =   77
               ToolTipText     =   "Informe o Deposito do Patrimônio"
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
            Begin SimpleCombo.Combo comFiltrarPatrimonio 
               Height          =   315
               Left            =   11280
               TabIndex        =   93
               ToolTipText     =   "Filtrar o Patrimônio na Grade"
               Top             =   3360
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   556
               AutoDropDown    =   -1  'True
               BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ListComboWidth  =   0
               ComboForecolor  =   16744576
            End
            Begin VB.Label labTotalPatrimonio 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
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
               Left            =   840
               TabIndex        =   96
               Top             =   3480
               Width           =   675
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Total:"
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
               Index           =   12
               Left            =   120
               TabIndex        =   95
               Top             =   3480
               Width           =   615
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Depósito"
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
               Left            =   7320
               TabIndex        =   78
               Top             =   240
               Width           =   855
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Nr. Serie"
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
               Left            =   3240
               TabIndex        =   76
               Top             =   240
               Width           =   855
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Observação"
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
               Index           =   23
               Left            =   9120
               TabIndex        =   46
               Top             =   240
               Width           =   1170
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Repos."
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
               Index           =   22
               Left            =   6000
               TabIndex        =   44
               Top             =   240
               Width           =   1230
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Compra"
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
               Index           =   21
               Left            =   4440
               TabIndex        =   42
               Top             =   240
               Width           =   1305
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Data Compra"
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
               Index           =   19
               Left            =   1680
               TabIndex        =   39
               Top             =   240
               Width           =   1275
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Patrimônio"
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
               Left            =   120
               TabIndex        =   37
               Top             =   240
               Width           =   1020
            End
            Begin VB.Label labTotalEmManutencao 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Left            =   6720
               TabIndex        =   35
               Top             =   3480
               Width           =   675
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Em Manutenção:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   240
               Index           =   11
               Left            =   4680
               TabIndex        =   34
               Top             =   3480
               Width           =   1710
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Locados:"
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
               Left            =   2280
               TabIndex        =   13
               Top             =   3480
               Width           =   975
            End
            Begin VB.Label labProduto 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Disponiveis:"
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
               Index           =   3
               Left            =   7800
               TabIndex        =   12
               Top             =   3480
               Width           =   1305
            End
            Begin VB.Label labTotalLocado 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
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
               Left            =   3480
               TabIndex        =   11
               Top             =   3480
               Width           =   675
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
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
               Left            =   2040
               TabIndex        =   10
               Top             =   3840
               Width           =   675
            End
            Begin VB.Label labTotalDisponivel 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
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
               Left            =   9120
               TabIndex        =   9
               Top             =   3480
               Width           =   675
            End
         End
         Begin VB.Frame FrameFaturamento 
            Caption         =   "Acessórios"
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
            Height          =   3615
            Index           =   2
            Left            =   -72000
            TabIndex        =   5
            Top             =   420
            Width           =   7935
            Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridAcessorios 
               Height          =   3135
               Left            =   120
               TabIndex        =   6
               Top             =   360
               Width           =   7695
               _ExtentX        =   13573
               _ExtentY        =   5530
               _Version        =   393216
               FixedCols       =   0
               BackColorBkg    =   -2147483643
               Appearance      =   0
               _NumberOfBands  =   1
               _Band(0).Cols   =   2
            End
         End
      End
      Begin SimpleCombo.Combo comUnidade 
         Height          =   315
         Left            =   8520
         TabIndex        =   21
         ToolTipText     =   "Informe a unidade de medida."
         Top             =   1320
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
      Begin SimpleCombo.Combo comboTipoDeProduto 
         Height          =   315
         Left            =   2040
         TabIndex        =   22
         ToolTipText     =   "Informe a Familia do Equipamento"
         Top             =   1320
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
      Begin SimpleCombo.Combo ComboLinhaDoProduto 
         Height          =   315
         Left            =   8520
         TabIndex        =   23
         ToolTipText     =   "Informe a Linha do Equipamento."
         Top             =   960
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
      Begin SimpleCombo.Combo ComboMarca 
         Height          =   315
         Left            =   2040
         TabIndex        =   24
         ToolTipText     =   "Informe a Marca do Equipamento."
         Top             =   960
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
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   27
         Left            =   720
         TabIndex        =   82
         Top             =   2400
         Width           =   1260
      End
      Begin VB.Label labProduto 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Vr. Venda Balcão:"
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
         Index           =   24
         Left            =   180
         TabIndex        =   65
         Top             =   2040
         Width           =   1785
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
         Index           =   10
         Left            =   7935
         TabIndex        =   33
         Top             =   1680
         Width           =   525
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Linha do Produto:"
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
         Left            =   6705
         TabIndex        =   32
         Top             =   960
         Width           =   1755
      End
      Begin VB.Label labProduto 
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
         Index           =   8
         Left            =   915
         TabIndex        =   31
         Top             =   600
         Width           =   1050
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Familia:"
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
         Left            =   1215
         TabIndex        =   30
         Top             =   1320
         Width           =   750
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Peso:"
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
         Left            =   7905
         TabIndex        =   29
         Top             =   2040
         Width           =   555
      End
      Begin VB.Label labProduto 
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
         Left            =   7590
         TabIndex        =   28
         Top             =   1320
         Width           =   870
      End
      Begin VB.Label labProduto 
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
         Index           =   1
         Left            =   1500
         TabIndex        =   27
         Top             =   1680
         Width           =   495
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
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
         Left            =   1215
         TabIndex        =   26
         Top             =   240
         Width           =   750
      End
      Begin VB.Label labProduto 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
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
         Left            =   1275
         TabIndex        =   25
         Top             =   960
         Width           =   690
      End
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   13680
      TabIndex        =   75
      Top             =   7920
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
      Picture         =   "Vendas_Produtos.frx":28C3
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   240
      Picture         =   "Vendas_Produtos.frx":2AAC
      Top             =   8040
      Width           =   5700
   End
End
Attribute VB_Name = "VendasProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstProdutos As New ADODB.Recordset
Dim rstUnidade As New ADODB.Recordset
Dim rstPatrimonio As New ADODB.Recordset
Dim SqlViewProdutos As String
Dim SqlViewSubGrupo As String
Dim SqlViewPatrimonio As String
Dim lSave As Boolean
Dim WhereIm As Boolean
Dim xExcluir As String
Dim FlagCopiandoEquipamento As Boolean
Private myWhoTable As Variant

Public Property Get PassVarWhoTable() As Variant
        PassVarWhoTable = myWhoTable
End Property

Public Property Let PassVarWhoTable(ByVal vNewValue As Variant)
         myWhoTable = vNewValue
End Property
Private Sub ExportarEquipamentos()

    Dim response, Exportar As String
    Dim contentType As String
    Dim url, login As String
    Dim resposta As String
    Dim EstoqueDisponivel As Integer
    Exportar = Exportar & txtIDProduto.Text & ";"
    Exportar = Exportar & EmpresaID & ";"
    Exportar = Exportar & txtCodigo.Text & ";"
    Exportar = Exportar & txtDescricaoResumida.Text & ";"
    Exportar = Exportar & ComboMarca.id & ";"
    Exportar = Exportar & comUnidade.id & ";"
    Exportar = Exportar & comboTipoDeProduto.id & ";"
    Exportar = Exportar & ComboLinhaDoProduto.id & ";"
    Exportar = Exportar & AjustaNum(txtPeso.Text, 2) & ";"
    Exportar = Exportar & txtNCM.Text & ";"
    Exportar = Exportar & labTotalDisponivel

    url = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_equipo&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&equipo[]="
    url = url & Exportar

    contentType = "text/plain;charset=utf-8"
    Dim Obj As MSXML2.XMLHTTP60
    Set Obj = New MSXML2.XMLHTTP60
    Obj.Open "GET", url
    Obj.setRequestHeader "Content-Type", contentType
    Obj.send
    resposta = Obj.responseText
    'MsgBox resposta

    Select Case Obj.status
        Case 401
            MsgBox ("Token não enviado ou inválido")
        Case 403
            MsgBox ("Token sem permissão")
    End Select
    Dim rstFaixaValoresMobile As New ADODB.Recordset
    Dim cmdFaixaValoresMobile As New ADODB.Command

    Set cmdFaixaValoresMobile.ActiveConnection = CnnConexao
        cmdFaixaValoresMobile.CommandText = "SPReturn_FaixaValores"
    Set rstFaixaValoresMobile = cmdFaixaValoresMobile.Execute(, txtIDProduto.Text, adCmdStoredProc)
    With rstFaixaValoresMobile
          Exportar = vbNullString
          If Not .EOF Then .MoveFirst
          Do While Not .EOF
                    Exportar = Exportar & !ID_Faixa & ";"
                    Exportar = Exportar & EmpresaID & ";"
                    Exportar = Exportar & !ID_Produto & ";"
                    Exportar = Exportar & !Faixa & ";"
                    Exportar = Exportar & AjustaNum(!Valor, 2) & ";"
                    Exportar = Exportar & AjustaNum(!ValorAdicional, 2)
                    .MoveNext
                    If Not .EOF Then Exportar = Exportar & "&faixas[]="
           Loop
           .Close
           Set cmdFaixaValoresMobile = Nothing
           Set rstFaixaValoresMobile = Nothing
     End With
     If Exportar <> vbNullString Then
     
             url = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_faixas&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&faixas[]="
             url = url & Exportar
             contentType = "text/plain;charset=utf-8"
             Set Obj = New MSXML2.XMLHTTP60
             Obj.Open "GET", url
             Obj.setRequestHeader "Content-Type", contentType
             Obj.send
             resposta = Obj.responseText
             'MsgBox Resposta
     End If
    
    'Marca
    If ComboMarca.id > 0 Then
             Exportar = vbNullString
             Exportar = Exportar & ComboMarca.id & ";"
             Exportar = Exportar & EmpresaID & ";"
             Exportar = Exportar & ComboMarca.Text
             url = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_marca&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&marcas[]="
             url = url & Exportar
        
             contentType = "text/plain;charset=utf-8"
             Set Obj = New MSXML2.XMLHTTP60
             Obj.Open "GET", url
             Obj.setRequestHeader "Content-Type", contentType
             Obj.send
             resposta = Obj.responseText
             'MsgBox Resposta
     End If
     
     'Unidades  de medida
     If comUnidade.id > 0 Then
            Exportar = vbNullString
            Exportar = Exportar & comUnidade.id & ";"
            Exportar = Exportar & EmpresaID & ";"
            Exportar = Exportar & comUnidade.Text
            url = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_unidade&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&unidade[]="
            url = url & Exportar
            contentType = "text/plain;charset=utf-8"
            Set Obj = New MSXML2.XMLHTTP60
            Obj.Open "GET", url
            Obj.setRequestHeader "Content-Type", contentType
            Obj.send
            resposta = Obj.responseText
            'MsgBox Resposta
     End If
     
    'Familia de Equipamentos
     If comboTipoDeProduto.id > 0 Then
           Exportar = vbNullString
           Exportar = Exportar & comboTipoDeProduto.id & ";"
           Exportar = Exportar & EmpresaID & ";"
           Exportar = Exportar & comboTipoDeProduto.Text
           url = "https://hibridusmobile.webduton.com.br/ws/cliente.php?table=tab_familia&token=gxcVC0ZKndCJZr9om453cMy7/1GenMfp1YmFVn1Hm60=&familia[]="
           url = url & Exportar
           contentType = "text/plain;charset=utf-8"
           Set Obj = New MSXML2.XMLHTTP60
           Obj.Open "GET", url
           Obj.setRequestHeader "Content-Type", contentType
           Obj.send
           resposta = Obj.responseText
           'MsgBox resposta
     End If
     
     Exit Sub
Erro:
            MsgBox Err.Description

End Sub
Private Sub SFiltrarGrade()
        Let SqlView = "SELECT Vendas_CadastroProdutosPatrimonio.Patrimonio, Vendas_CadastroProdutosPatrimonio.ID_Patrimonio, Vendas_CadastroProdutosPatrimonio.ID_Produto, Vendas_CadastroProdutosPatrimonio.DataCompra, Vendas_CadastroProdutosPatrimonio.NotaFiscal, Vendas_CadastroProdutosPatrimonio.ValorCompra, Vendas_CadastroProdutosPatrimonio.ValorVenda, Vendas_CadastroProdutosPatrimonio.Contrato, Vendas_CadastroProdutosPatrimonio.ID_Pedido, Cadastro_Clientes.Nome AS Cliente, Cadastro_Clientes.ID_Cliente, Vendas_CadastroProdutosPatrimonio.Situacao, Vendas_CadastroProdutosPatrimonio.ID_Deposito, Tabela_Depositos.Descricao AS Deposito, Vendas_CadastroProdutosPatrimonio.FlagManutencao "
        SqlView = SqlView & " FROM (Vendas_CadastroProdutosPatrimonio LEFT JOIN Cadastro_Clientes ON Vendas_CadastroProdutosPatrimonio.ID_Cliente = Cadastro_Clientes.ID_Cliente) LEFT JOIN Tabela_Depositos ON Vendas_CadastroProdutosPatrimonio.ID_Deposito = Tabela_Depositos.ID_Deposito "
        SqlView = SqlView & " Where Vendas_CadastroProdutosPatrimonio.Patrimonio like '" & comFiltrarPatrimonio.Text & "'  And Vendas_CadastroProdutosPatrimonio.FlagExclusao = False"
        SqlView = SqlView & " ORDER BY Vendas_CadastroProdutosPatrimonio.Patrimonio "

        Set rstPatrimonio = CreateObject("ADODB.RecordSet")
        Set rstPatrimonio.ActiveConnection = CnnConexao
            rstPatrimonio.Open SqlView, , adOpenKeyset, adCmdTable

       With rstPatrimonio
              STitlePatrimonio
              labTotalLocado.Caption = 0
              labTotalDisponivel.Caption = 0
              labTotalEmManutencao.Caption = 0
              Do While Not .EOF
                        
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 0) = !ID_Patrimonio
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 1) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 2) = IIf(IsNull(!DataCompra), vbNullString, !DataCompra)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 3) = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 4) = IIf(IsNull(!ValorCompra), vbNullString, Format(!ValorCompra, cMaskCurrency))
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 5) = IIf(IsNull(!ValorVenda), vbNullString, Format(!ValorVenda, cMaskCurrency))
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 6) = IIf(IsNull(!Deposito), vbNullString, !Deposito)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 7) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 8) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 9) = IIf(IsNull(!ID_Pedido), vbNullString, !ID_Pedido)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 10) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 11) = IIf(IsNull(!ID_Cliente), vbNullString, !ID_Cliente)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 12) = IIf(IsNull(!ID_Produto), vbNullString, !ID_Produto)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 13) = IIf(!FlagManutencao = True, 1, 0)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 14) = IIf(IsNull(!ID_Deposito), 0, !ID_Deposito)
                       S_FlexGridColor MSHFlexGridPatrimonio
                       
                       MSHFlexGridPatrimonio.AddItem vbNullString
                       .MoveNext
                Loop
         End With

End Sub

Private Sub SaldoEstoque()
        On Error Resume Next
        txtDisponivel.Text = txtEstoque.Text - txtEmObras.Text - txtEmManutencao.Text
End Sub
Private Sub SEstoque(argID As Long)
      
        If ChkControlarEstoque.Value = 0 Then
            txtEstoque.Text = 0: txtEmObras.Text = 0: txtEmManutencao.Text = 0: txtDisponivel.Text = 0
            Exit Sub
        End If

        Dim rstEstoque As New ADODB.Recordset
        Dim cmdEstoque As New ADODB.Command
        
        Set cmdEstoque.ActiveConnection = CnnConexao
            cmdEstoque.CommandText = "SPReturn_EquipamentoEmObras"
        Set rstEstoque = cmdEstoque.Execute(, txtIDProduto.Text, adCmdStoredProc)
        With rstEstoque
              If Not .EOF Then
                 If Not IsNull(!EmObras) Then txtEmObras.Text = !EmObras
              End If
               .Close
               Set rstEstoque = Nothing
               Set cmdEstoque = Nothing
         End With
         
         Set cmdEstoque.ActiveConnection = CnnConexao
             cmdEstoque.CommandText = "SPReturn_EquipamentoEmManutencao"
         Set rstEstoque = cmdEstoque.Execute(, txtIDProduto.Text, adCmdStoredProc)
         With rstEstoque
              If Not .EOF Then
                      If Not IsNull(!EmManutencao) Then txtEmManutencao.Text = !EmManutencao
              End If
              .Close
              Set rstEstoque = Nothing
              Set cmdEstoque = Nothing
         End With
         txtDisponivel.Text = CDbl(txtEstoque.Text) - CDbl(txtEmObras.Text) - CDbl(txtEmManutencao.Text)
         
End Sub

Private Sub STitleAcessorios()
        With MSHFlexGridAcessorios
                    .Clear: .Rows = 2: .Cols = 4: .Row = 0
                    .Col = 0: .ColWidth(0) = 0
                    .Col = 1: .ColWidth(1) = 1500: .Text = "Codigo": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 2: .ColWidth(2) = 4500: .Text = "Descrição": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 3: .ColWidth(3) = 1500: .Text = "Qtde.": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .BackColorFixed = &HC00000
        End With
            
End Sub

Private Sub STitleReplicarPatrimonios()
        With MSHFlexGridReplicarPatrimonios
                    .Clear: .Rows = 2: .Cols = 9: .Row = 0
                    .Col = 0: .ColWidth(0) = 0
                    .Col = 1: .ColWidth(1) = 2500: .Text = "Patrimônio": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 2: .ColWidth(2) = 1400: .Text = "Nr. Serie": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 3: .ColWidth(3) = 1200: .Text = "Data Compra": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 4: .ColWidth(4) = 1500: .Text = "Valor Compra": .ColAlignmentFixed(4) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 5: .ColWidth(5) = 1500: .Text = "Valor Venda": .ColAlignmentFixed(5) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 6: .ColWidth(6) = 1500: .Text = "Depósito.": .ColAlignmentFixed(6) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 7: .ColWidth(7) = 2910: .Text = "Situação.": .ColAlignmentFixed(7) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                    .Col = 8: .ColWidth(8) = 0: .Text = "ID Deposito."
                    .BackColorFixed = &HC00000
        End With
            
End Sub

 Private Sub STitleValores()
          With MSHFlexGridValores
                .Clear: .Rows = 2: .Cols = 4: .Row = 0
                .Col = 0: .Text = vbNullString: .ColWidth(0) = 0
                .Col = 1: .ColWidth(1) = 1000: .Text = "Nr. Dias": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&: .ColAlignment(1) = flexAlignCenterCenter
                .Col = 2: .ColWidth(2) = 2000: .Text = "Valor R$": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 3: .ColWidth(3) = 2000: .Text = "Valor Adicional": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .BackColorFixed = &HC00000
                .Row = 1: .Col = 1
        End With
End Sub

Private Sub STitlePatrimonio()
        
        With MSHFlexGridPatrimonio
                .Clear: .Rows = 2: .Cols = 15: .Row = 0
                .Col = 0: .ColWidth(0) = 0
                .Col = 1: .ColWidth(1) = 1200: .Text = "Patrimonio": .ColAlignmentFixed(1) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 2: .ColWidth(2) = 1200: .Text = "Data Compra": .ColAlignmentFixed(2) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 3: .ColWidth(3) = 900: .Text = "Nr. Serie": .ColAlignmentFixed(3) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 4: .ColWidth(4) = 1100: .Text = "Vr. Compra": .ColAlignmentFixed(4) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 5: .ColWidth(5) = 1000: .Text = "Vr. Venda": .ColAlignmentFixed(5) = flexAlignCenterCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 6: .ColWidth(6) = 1500: .Text = "Depósito": .ColAlignmentFixed(6) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 7: .ColWidth(7) = 1550: .Text = "Situação": .ColAlignmentFixed(7) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 8: .ColWidth(8) = 850: .Text = "Contrato": .ColAlignmentFixed(8) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 9: .ColWidth(9) = 750: .Text = "Pedido": .ColAlignmentFixed(9) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 10: .ColWidth(10) = 3000: .Text = "Cliente": .ColAlignmentFixed(10) = flexAlignLeftCenter: .CellFontBold = True: .CellForeColor = &HFFFF&
                .Col = 11: .ColWidth(11) = 0
                .Col = 12: .ColWidth(12) = 0
                .Col = 13: .ColWidth(13) = 0
                .Col = 14: .ColWidth(14) = 0
                .BackColorFixed = &HC00000
        End With
End Sub

Private Sub SAtualizaVisaoEstoque(argCodigo As String)
        If Trim(argCodigo) = vbNullString Then Exit Sub
        Dim cmdEstoque As New ADODB.Command
        Dim rstEstoque As New ADODB.Recordset

        Set cmdEstoque.ActiveConnection = CnnConexao
            cmdEstoque.CommandText = "SPEstoque_ReturnControleEstoque"
        Set rstEstoque = cmdEstoque.Execute(, Array(argCodigo, EmpresaID), adCmdStoredProc)
          
        rstEstoque.Close
        Set rstEstoque = Nothing
        S_EndOFMessage
End Sub
Private Function FVerificaPatrimonioExiste(argPatrimonio As String) As Boolean
        Dim rstVerificaPatrimonioExiste As New ADODB.Recordset
        Dim cmdVerificaPatrimonioExiste As New ADODB.Command
        
        Set cmdVerificaPatrimonioExiste.ActiveConnection = CnnConexao
            cmdVerificaPatrimonioExiste.CommandText = "SPReturn_VerificaPatrimonioExiste"
        Set rstVerificaPatrimonioExiste = cmdVerificaPatrimonioExiste.Execute(, argPatrimonio, adCmdStoredProc)
        With rstVerificaPatrimonioExiste
             If .RecordCount > 0 Then
                If !ID_Patrimonio <> txtIDPatrimonio.Text Then
                        S_ErroBox "Este Codigo de Patrimônio " & argPatrimonio & " já está cadastrado.", "Patrimonio já existe.", "Validação de Dados"
                        FVerificaPatrimonioExiste = True
                        Exit Function
                End If
             End If
        End With
        FVerificaPatrimonioExiste = False

End Function
Private Sub StoCopiarEquipamento()
        If txtIDProduto.Text = "" Then
               S_ErroBox "Para copiar um equipamento, é necessário ter um equipamento já gravado na tela.", "Pesquise o Equipamento que Deseja copiar.", "Validação de Dados"
               Exit Sub
        End If
        
        If MsgBox("Deseja Realmente copiar esse Equipamento?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Solicitação de Copia de Equipamento") = vbNo Then GoTo GoSToSaveCopia
        
        Dim axDescricao, axPeso, axCST, axNCM, axAliquotaIBPT, axValorVenda  As String
        Dim axID_Marca, axID_Unidade, axID_TipoDeProduto, axID_LinhaDoProduto As Integer
        Dim axFlagControlarEstoque
        
        axDescricao = txtDescricaoResumida.Text
        axPeso = txtPeso.Text
        axCST = txtCST.Text
        axNCM = txtNCM.Text
        axValorVenda = TxtValorVenda.Text
        axID_Marca = ComboMarca.id
        axID_Unidade = comUnidade.id
        axID_TipoDeProduto = comboTipoDeProduto.id
        axID_LinhaDoProduto = ComboLinhaDoProduto.id
        axFlagControlarEstoque = ChkControlarEstoque.Value
        FlagCopiandoEquipamento = True
        
        SToNew
        txtDescricaoResumida.Text = axDescricao
        txtPeso.Text = axPeso
        txtCST.Text = axCST
        txtNCM.Text = axNCM
        TxtValorVenda.Text = axValorVenda
        ComboMarca.id = axID_Marca
        comUnidade.id = axID_Unidade
        comboTipoDeProduto.id = axID_TipoDeProduto
        ComboLinhaDoProduto.id = axID_LinhaDoProduto
        ChkControlarEstoque.Value = axFlagControlarEstoque
        
        txtCodigo.SetFocus
GoSToSaveCopia:
        S_EndOFMessage
End Sub
Private Sub SCombos()

                  Dim CountForParcelas As Integer
                  For CountForParcelas = 1 To 60
                         ComboReplicar.AddItem F_Zero(CStr(CountForParcelas), 2)
                  Next
          S_Message "Carregando combo de Unidade..."
                  Dim rstCombos As New ADODB.Recordset
                  Let SqlView = "SPVendas_CboTabelaUnidadeDeMedidas"
                  Set rstCombos = CreateObject("ADODB.RecordSet")
                  Set rstCombos.ActiveConnection = CnnConexao
                      rstCombos.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstCombos
                           If .RecordCount > 0 Then
                              .MoveLast: .MoveFirst
                              comUnidade.DataArray = .GetRows(.RecordCount)
                           End If
                           .Close
                           Set rstCombos = Nothing
                    End With

        S_Message "Carregando combo de Tipo de Produto..."
                  Let SqlView = "SELECT SystemTabelaCbo_TipoDeProduto.ID_TipoDeProduto, SystemTabelaCbo_TipoDeProduto.Descricao" & _
                                             " From SystemTabelaCbo_TipoDeProduto " & _
                                             " Where (((SystemTabelaCbo_TipoDeProduto.FlagExclusao) = False))" & _
                                             " ORDER BY SystemTabelaCbo_TipoDeProduto.Descricao"
                  Set rstCombos = CreateObject("ADODB.RecordSet")
                  Set rstCombos.ActiveConnection = CnnConexao
                     rstCombos.Open SqlView, , adOpenKeyset, adCmdTable

                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          comboTipoDeProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                  End With


        S_Message "Carregando combo de Linha de produto..."
                  Let SqlView = "SPVendas_CboTabelaLinhaDoProduto"
                  Set rstCombos = CreateObject("ADODB.RecordSet")
                  Set rstCombos.ActiveConnection = CnnConexao
                      rstCombos.Open SqlView, , adOpenKeyset, adCmdTable

                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboLinhaDoProduto.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                  End With
 
          S_Message "Carregando combo de Linha de produto..."
                  Let SqlView = "Pesquisa_Marcas"
                  Set rstCombos = CreateObject("ADODB.RecordSet")
                  Set rstCombos.ActiveConnection = CnnConexao
                      rstCombos.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboMarca.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                  End With
         
         S_Message "Carregando combo de Linha de produto..."
                  Let SqlView = "Pesquisa_Depositos"
                  Set rstCombos = CreateObject("ADODB.RecordSet")
                  Set rstCombos.ActiveConnection = CnnConexao
                      rstCombos.Open SqlView, , adOpenKeyset, adCmdTable

                  With rstCombos
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          ComboDeposito.DataArray = .GetRows(.RecordCount)
                       End If
                       .Close
                       Set rstCombos = Nothing
                  End With
         S_EndOFMessage
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Produtos"
            .PassVarWhoOrder = "Codigo|DescricaoResumida"
            .PassVarWhoTitule = "Relatório de Equipamentos"
            .PassVarWhoCheck = "Selecione aqui todos os Equipamentos"
            .PassVarWhoSql = IIf(IniToShowComboCode, "SPReturn_VendasCadastroProdutos_Code", "SPReturn_VendasCadastroProdutos")
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Produto"
            .Show
        End With
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstProdutos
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

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SMarcarCelulaAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
        For Forloop = 0 To Grade.Cols - 1
            Grade.Col = Forloop
            Grade.CellBackColor = CorAUsar
        Next
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Dim ContaLinha As Integer
        Dim CountLine As Integer

        Let ContaLinha = 0
        aGrade.SetFocus
        For ContaLinha = 1 To aGrade.Rows - 1
            'SendKeys "{DOWN}", True
        Next
        aGrade.Col = 1
End Sub

Private Sub SToCarregarProdutosParaReplicar()
        If ComboReplicar.Text = "" Then ComboReplicar.Text = 0
        Dim Contador As Integer
        Contador = 1
        With MSHFlexGridReplicarPatrimonios
              STitleReplicarPatrimonios
              Do While Contador <= Val(ComboReplicar.Text)
                       
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 1) = vbNullString
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 2) = IIf(IsNull(TxtNotaFiscal.Text), vbNullString, TxtNotaFiscal.Text)
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 3) = IIf(IsNull(actDataCompra.Text), vbNullString, actDataCompra.Text)
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 4) = IIf(IsNull(txtValorCompra.Text), vbNullString, Format(txtValorCompra.Text, cMaskCurrency))
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 5) = IIf(IsNull(TxtValorVenda.Text), vbNullString, Format(TxtValorVenda.Text, cMaskCurrency))
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 6) = IIf(IsNull(ComboDeposito.Text), vbNullString, ComboDeposito.Text)
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 7) = IIf(IsNull(txtSituacao.Text), vbNullString, txtSituacao.Text)
                       MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Rows - 1, 8) = IIf(IsNull(ComboDeposito.id), 0, ComboDeposito.id)
                       MSHFlexGridReplicarPatrimonios.AddItem vbNullString
                       Contador = Contador + 1
               Loop
         End With

End Sub

Private Sub actDataCompra_GotFocus()
        With actDataCompra
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub actDataCompra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then TxtNotaFiscal.SetFocus
End Sub

Private Sub actDataCompra_LostFocus()
        actDataCompra.BackColor = IniColorLostFocus
End Sub

Private Sub CmdPatrimonios_Click(Index As Integer)
        On Error GoTo errorPatrimonio

        Select Case Index
               Case 0
                     If Not FVerificaDadosPatrimonio("Patrimonio") Then Exit Sub
                     If Not FVerificaDadosPatrimonio("Data") Then Exit Sub
                     If Not FVerificaDadosPatrimonio("Nota") Then Exit Sub
                     If Not FVerificaDadosPatrimonio("ValorCompra") Then Exit Sub
                     If Not FVerificaDadosPatrimonio("ValorVenda") Then Exit Sub
                     If Not FVerificaDadosPatrimonio("ControlarEstoque") Then Exit Sub
                     If txtIDPatrimonio.Text = vbNullString And FVerificaPatrimonioExiste(txtPatrimonio.Text) Then Exit Sub
                     
                     If MsgBox(xExcluir & vbCrLf & "Deseja Realmente " & IIf(txtIDPatrimonio.Text <> vbNullString, "Alterar", "Incluir") & " este Patrimonio?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
                     If txtIDPatrimonio.Text <> vbNullString Then
                           CnnConexao.Execute ("Update Vendas_CadastroProdutosPatrimonio set " & _
                                                "  ID_Produto = " & txtIDProduto.Text & _
                                                ", Patrimonio = '" & txtPatrimonio.Text & "'" & _
                                                ", DataCompra = '" & actDataCompra.Text & "'" & _
                                                ", NotaFiscal = '" & TxtNotaFiscal.Text & "'" & _
                                                ", ID_Deposito = " & ComboDeposito.id & _
                                                ", ValorCompra = " & Replace(Replace(txtValorCompra.Text, ".", ""), ",", ".") & _
                                                ", ValorVenda = " & Replace(Replace(TxtValorVenda.Text, ".", ""), ",", ".") & _
                                                ", Situacao = '" & txtSituacao.Text & "'" & _
                                                " where ID_Patrimonio = " & txtIDPatrimonio.Text)
                     Else
                           If txtIDProduto.Text = vbNullString Then
                               StosavePatrimonio
                           End If
                          
                     
                           Dim IncluirPatrimonio As String
                           IncluirPatrimonio = ("Insert Into Vendas_CadastroProdutosPatrimonio (ID_Empresa, ID_Produto, Patrimonio, DataCompra, NotaFiscal, ValorCompra, ValorVenda, ID_Deposito, Situacao, ID_Cliente, Contrato, ID_Pedido, DataCadastro) " & _
                                               "Values (" & EmpresaID & ", " & txtIDProduto.Text & ", '" & txtPatrimonio.Text & "', '" & actDataCompra.Text & "', '" & TxtNotaFiscal.Text & "', " & Replace(Replace(txtValorCompra.Text, ".", ""), ",", ".") & ", " & Replace(Replace(TxtValorVenda.Text, ".", ""), ",", ".") & ", " & ComboDeposito.id & ", '" & IIf(txtSituacao.Text = "", Null, txtSituacao.Text) & "', 0, '" & Null & "',0, '" & Date & "')")
                     
                      
                           CnnConexao.Execute IncluirPatrimonio
                     
                     End If
                     SPatrimonio txtIDProduto.Text
                     SToNewPatrimonio
               Case 1
                    If txtPatrimonioAlugado.Text <> "0" Then
                           S_ErroBox "Este Patrimonio está locado. Não pode ser excluido.", _
                                     "Patrimonio Locado.", _
                                     "Validação de Dados"
                           Exit Sub
                    End If
                    If txtIDPatrimonio.Text = vbNullString Then
                          S_ErroBox "Patrimonio não informado.", _
                                    "Para excluir o Patrimonio clique 2 vezes na grade para carregar o dados do Patrimonio.", _
                                    "Validação de Dados"
                           Exit Sub
                    
                    End If
  
                     If MsgBox(xExcluir & vbCrLf & "Deseja Realmente exluir este Patrimonio?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo GoMSHFlexGridOrcamento
        
                     S_Message "Excluido da grade..."
                     CnnConexao.Execute "Delete from Vendas_CadastroProdutosPatrimonio " & _
                                        "Where ID_Patrimonio = " & txtIDPatrimonio.Text
                     
                     SPatrimonio txtIDProduto.Text
                     
              Case 2
                     STitleReplicarPatrimonios
                     FrameReplicarPatrimonio.Visible = True
                     FrameReplicarPatrimonio.Top = 0
                     ComboReplicar.SetFocus
                     'ComboReplicar.Text = "00"
              Case 3
                    If MsgBox("Essa opção atualiza o Valor de Reposição dos Patrimônios.Deseja continuar?", vbInformation + vbYesNo, "Consistencia de Dadps") = vbNo Then GoTo GoMSHFlexGridOrcamento
                    If TxtValorVenda.Text <> "" Then
                            CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ValorVenda =  " & CDbl(TxtValorVenda.Text) & _
                                               " Where ID_Produto = " & txtIDProduto.Text
                            SPatrimonio txtIDProduto.Text
                    Else
                           S_ErroBox "Essa opção serve para atualiza o Preço de Reposição dos Patrimonios.", _
                                     "Informe o campo Preço de Reposição e clique em Atualizar.", _
                                     "Validação de Dados"
                    End If
              
        End Select
        'SPatrimonio txtIDProduto.Text
        'SToNewPatrimonio
        
GoMSHFlexGridOrcamento:
       S_EndOFMessage
       Exit Sub
       
errorPatrimonio:
       S_ErroBox "Erro ao gravar o Patrimonio...", _
                 "Verifique se há informações imcompativeis...", _
                 "Validação de Campos."

End Sub
Private Function FVerificaDadosPatrimonio(aField As String) As Boolean

        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Patrimonio"
                    If Trim(txtPatrimonio.Text) = vbNullString Then
                        S_ErroBox "Patrimonio não foi informado...", _
                                  "O campo Patrimonio não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "DataCompra"
                       If Trim(actDataCompra.Text) = vbNullString Then
                          S_ErroBox "Data de Compra não foi informada...", _
                                    "O campo Data de Compra não pode ficar vazio...", _
                                    "Validação de Campos."
                          Flag = False
                       End If
               Case "Nota"
                    If Trim(TxtNotaFiscal.Text) = vbNullString Then
                        S_ErroBox "Nota Fiscal não foi informada...", _
                                  "O campo Nota Fiscal não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "ValorCompra"
                    If Trim(txtValorCompra.Text) = vbNullString Then
                        S_ErroBox "Valor de Compra não foi informado...", _
                                  "O campo Valor de Compra não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
              Case "ValorVenda"
                    If Trim(TxtValorVenda.Text) = vbNullString Then
                        S_ErroBox "Valor de Venda não foi informado...", _
                                  "O campo Valor de Venda não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
              Case "ValorVenda"
                    If Trim(TxtValorVenda.Text) = vbNullString Then
                        S_ErroBox "Valor de Venda não foi informado...", _
                                  "O campo Valor de Venda não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
                                   Case "ControlarEstoque"
    
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Patrimonio": txtPatrimonio.SetFocus
                  Case "DataCompra": actDataCompra.SetFocus
                  Case "Nota": TxtNotaFiscal.SetFocus
                  Case "ValorCompra": txtValorCompra.SetFocus
                  Case "ValorVenda": TxtValorVenda.SetFocus
           End Select
        End If
        FVerificaDadosPatrimonio = Flag
End Function


Private Sub cmdRefresh_Click()
        If txtIDProduto.Text <> "" Then SPatrimonio txtIDProduto.Text
End Sub

Private Sub ComboDeposito_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtSituacao.SetFocus
End Sub

Private Sub ComboLinhaDoProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comboTipoDeProduto.SetFocus
End Sub

Private Sub ComboMarca_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ComboLinhaDoProduto.SetFocus
End Sub

Private Sub ComboReplicar_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SToCarregarProdutosParaReplicar
End Sub

Private Sub comboTipoDeProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then comUnidade.SetFocus
End Sub


Private Sub CommandButtonTable_Click(Index As Integer)
        Dim F As Integer
        With MSHFlexGridPatrimonio
            For F = 1 To .Rows - 1
            If .TextMatrix(F, 1) = txtPatrimonio.Text Then
                .Row = F
                MSHFlexGridPatrimonio.Col = 1
                MSHFlexGridPatrimonio.TopRow = F
                MSHFlexGridPatrimonio.CellBackColor = vbGreen
                Exit For
            End If
            Next F
        End With
End Sub

Private Sub comFiltrarPatrimonio_Click()
          SFiltrarGrade
End Sub

Private Sub comFiltrarPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SFiltrarGrade
End Sub

Private Sub comUnidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCST.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF4: If F_Password(IDUsuario, "EQUI_REPORT") Then SToReport
               Case vbKeyF5: If F_Password(IDUsuario, "EQUI_SEARCH") Then SToSearch
               Case vbKeyF6: If F_Password(IDUsuario, "EQUI_EXCLUDE") Then SToExclude
               Case vbKeyF7: If F_Password(IDUsuario, "EQUI_SAVE") Then SToSave
               Case vbKeyF8: If F_Password(IDUsuario, "EQUI_NEW") Then SToNew
               Case vbKeyHome: If Shift = 1 And F_Password(IDUsuario, "EQUI_MOVEFIRST") Then SToNextRegister
               Case vbKeyEnd: If Shift = 1 And F_Password(IDUsuario, "EQUI_MOVEFIRST") Then SToPreviousRegister
               Case vbKeyPageUp: If Shift = 1 And F_Password(IDUsuario, "EQUI_MOVEFIRST") Then SToFirstRegister
               Case vbKeyPageDown: If Shift = 1 And F_Password(IDUsuario, "EQUI_MOVEFIRST") Then SToLastRegister
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
     
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Janela de Equipamentos..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  Show
                  S_BackColor Me
                  Me.Top = 50
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroProdutos") Then GoTo GoForm_Load
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                
                  Let SqlViewProdutos = "Select * From Vendas_CadastroProdutos " & _
                                        "Where (((Vendas_CadastroProdutos.FlagExclusao)=False) and ((Vendas_CadastroProdutos.ID_Empresa)=" & EmpresaID & ")) Order By Vendas_CadastroProdutos.DescricaoResumida"
                  Let SqlViewSubGrupo = "SPVendas_ReturnCadastroSubGrupo"
                                                            
        S_Message "Abrindo tabela Produtos..."
                   Set rstProdutos = CreateObject("ADODB.RecordSet")
                   Set rstProdutos.ActiveConnection = CnnConexao
                       rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable
                   
                   STitleAcessorios
                   STitlePatrimonio
                   STitleValores
                   
                   'atualiza Produtos com Cliente nulo
                   CnnConexao.Execute "Update Vendas_CadastroProdutosPatrimonio set ID_Cliente = 0 Where isnull(ID_Cliente)"
       
        S_Message "Configuraçao local..."
                  S_ShotCutKeyBaseboard rstProdutos.AbsolutePosition, rstProdutos.RecordCount, Me
                  WhereIm = False
                  SCombos
        
        S_Message "Posicionamento de registro..."
                  SSTabEquipamentos.Tab = 0
                  SToNew
                  SPosicionamento
                  LiberaEquipamentos
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "EQUI_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "EQUI_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "EQUI_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "EQUI_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "EQUI_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "EQUI_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "EQUI_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "EQUI_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "EQUI_NEW")
                  
                  txtCodigo.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoForm_Load:
        S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstProdutos.Close
        Set rstProdutos = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 14: StoCopiarEquipamento
               Case 13: SToCarregarProdutosParaReplicar
               Case 12: STitleReplicarPatrimonios
               Case 11: FrameReplicarPatrimonio.Visible = False: txtPatrimonio.SetFocus
               Case 10: SToSaveReplicarPatrimonio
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


Private Sub MSHFlexGridAcessorios_Click()
        S_ToMarkActiveCell MSHFlexGridAcessorios.Col, MSHFlexGridAcessorios.Row, MSHFlexGridAcessorios
End Sub

Private Sub MSHFlexGridAcessorios_DblClick()
        On Error GoTo errGridAcessoriosExcluir
        With MSHFlexGridAcessorios
             .Col = 0: Let SqlView = .Text
             .Col = 2: Let SqlView = SqlView & " - " & .Text
             If Len(Trim(.Text)) = 0 Then
                MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                Exit Sub
             End If
             If MsgBox(SqlView & vbCrLf & "Deseja Realmente Excluir este Acessório?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo errGridAcessoriosExcluir
             'remove a linha
             If txtIDProduto.Text = vbNullString Then
                   MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 0) = vbNullString
                   MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 1) = vbNullString
                   MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 2) = vbNullString
                   MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 3) = vbNullString

             Else
                   If .Row > 0 Then
                      .RemoveItem .Row
                      .AddItem vbNullString
                   End If
             End If
        End With

errGridAcessoriosExcluir:
        S_EndOFMessage
End Sub

Private Sub MSHFlexGridAcessorios_GotFocus()
      WhereIm = True
End Sub

Private Sub MSHFlexGridAcessorios_KeyPress(KeyAscii As Integer)
            On Error GoTo errMSHFlexGridAcessorios
            
            With MSHFlexGridAcessorios
                 Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                    Case vbKeyReturn
                         Select Case .Col
                                Case 1 'Codigo do Acessório
                                     If Trim(.Text) = vbNullString Then
                                        If MsgBox("Deseja gravar os Acessórios?", vbInformation + vbYesNo + vbDefaultButton2, "Pedido de gravação") = vbYes Then
                                           SToSave
                                        Else
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                        End If
                                     Else
                                        '
                                        Dim rstAcessorios As New ADODB.Recordset
                                        Dim CmdAcessorios As New ADODB.Command
                                           
                                        Set CmdAcessorios.ActiveConnection = CnnConexao
                                            CmdAcessorios.CommandText = "SPVendas_ReturnComponentes"
                                        Set rstAcessorios = CmdAcessorios.Execute(, .Text, adCmdStoredProc)
                                        
                                        If rstAcessorios.RecordCount > 0 Then
                                           .TextMatrix(.Row, 0) = rstAcessorios!ID_Componente
                                           .TextMatrix(.Row, 2) = IIf(IsNull(rstAcessorios!DescricaoResumida), vbNullString, rstAcessorios!DescricaoResumida)
                                           S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                        Else
                                           S_ErroBox "Acessório não foi localizado...", _
                                                     "O código do Acessório informado não foi localizado no cadastro de Acessórios. Verifique se realmente existe pelo cadastro de Acessórios.", _
                                                     "Validação de Produtos."
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                        End If
                                        rstAcessorios.Close
                                        Set rstAcessorios = Nothing
                                        Set CmdAcessorios = Nothing
                                        
                                        .Col = 3
                                        .SetFocus
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     End If
                                Case 2 'Descrição
                                     .Col = 3
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                Case 3 'Quantidade
                                    If .Text = vbNullString Then
                                        S_ErroBox "Quantidade de Acessórios não pode ficar em branco.", _
                                                  "Preencha a Quantidade de Acessórios.", _
                                                  "Validação da linha da grade"
                                        .SetFocus
                                        Exit Sub
                                     End If
                                     If .TextMatrix(.Rows - 1, 1) <> vbNullString Then .AddItem vbNullString
                                     
                                     S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridAcessorios
 
                                     .SetFocus
                                     .Row = .Rows - 1
                                     .Col = 1
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                     .SetFocus
 
                                     SLastLine MSHFlexGridAcessorios
                              End Select
                         Case vbKeyBack
                              If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridAcessorios
                                    .Text = Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                          Case Else
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then .Text = .Text + Chr(KeyAscii)
                   End Select
            End With

            Exit Sub

GoMSHFDetalhes:
               MSHFlexGridAcessorios.Col = 1: MSHFlexGridAcessorios.Row = 1
               S_ToMarkActiveCell MSHFlexGridAcessorios.Col, MSHFlexGridAcessorios.Row, MSHFlexGridAcessorios
               MSHFlexGridAcessorios.SetFocus
               S_EndOFMessage
               Exit Sub

errMSHFlexGridAcessorios:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
            Exit Sub
            
End Sub

Private Sub MSHFlexGridAcessorios_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyDelete Then
             On Error GoTo ErrGridAcessoriosExcluirKeyUP
             With MSHFlexGridAcessorios
                  .Col = 0: Let SqlView = .Text
                  .Col = 2: Let SqlView = SqlView & " - " & .Text
                  If Len(Trim(.Text)) = 0 Then
                     MsgBox "Não há informações nesta linha. Escolha uma linha com dados para exluir.", vbCritical, "Verificação de Dados"
                     Exit Sub
                  End If
                  If MsgBox(SqlView & vbCrLf & "Deseja Realmente Excluir este Acessório?", vbInformation + vbYesNo, "Pedido de Exclusão") = vbNo Then GoTo ErrGridAcessoriosExcluirKeyUP
                  'remove a linha
                  If txtIDProduto.Text = vbNullString Then
                           MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 0) = vbNullString
                           MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 1) = vbNullString
                           MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 2) = vbNullString
                           MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Row, 3) = vbNullString

                  Else
                        If .Row > 0 Then
                           .RemoveItem .Row
                           .AddItem vbNullString
                        End If
                 End If
             End With
       End If
       
ErrGridAcessoriosExcluirKeyUP:
       S_EndOFMessage
End Sub


Private Sub MSHFlexGridPatrimonio_Click()
         S_ToMarkActiveCell MSHFlexGridPatrimonio.Col, MSHFlexGridPatrimonio.Row, MSHFlexGridPatrimonio
         WhereIm = False
End Sub

Private Sub MSHFlexGridPatrimonio_DblClick()

        With MSHFlexGridPatrimonio
            txtIDPatrimonio.Text = .TextMatrix(.Row, 0)
            txtPatrimonio.Text = .TextMatrix(.Row, 1)
            actDataCompra.Text = .TextMatrix(.Row, 2)
            TxtNotaFiscal.Text = .TextMatrix(.Row, 3)
            txtValorCompra.Text = Format(.TextMatrix(.Row, 4), cMaskCurrency)
            TxtValorVenda.Text = Format(.TextMatrix(.Row, 5), cMaskCurrency)
            txtSituacao.Text = .TextMatrix(.Row, 7)
            txtPatrimonioAlugado = .TextMatrix(.Row, 9)
            If MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Row, 14) <> "" Then ComboDeposito.id = MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Row, 14)
            txtLinhaGridPatrimonio.Text = .Row
        End With
        txtPatrimonio.SetFocus

End Sub


Private Sub MSHFlexGridPatrimonio_SelChange()
        S_ToMarkRowsActive MSHFlexGridPatrimonio.Row, MSHFlexGridPatrimonio
        MSHFlexGridPatrimonio.Col = 1
End Sub


Private Sub MSHFlexGridReplicarPatrimonios_DblClick()
        S_ToMarkActiveCell MSHFlexGridReplicarPatrimonios.Col, MSHFlexGridReplicarPatrimonios.Row, MSHFlexGridReplicarPatrimonios
End Sub

Private Sub MSHFlexGridReplicarPatrimonios_KeyPress(KeyAscii As Integer)
            On Error GoTo errMSHFlexGridValores
            
            With MSHFlexGridReplicarPatrimonios
                 Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicarPatrimonios
                    Case vbKeyReturn
                         Select Case .Col
                                Case 1 'Patrimonio
                                     If Trim(.Text) = vbNullString Then
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                     Else
                                        .Col = 2
                                        .SetFocus
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicarPatrimonios
                                     End If
                             
                              Case 2 'Nr. Serie
                                     If Trim(.Text) = vbNullString Then
                                           .TextMatrix(.Row, 2) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                     Else
                                        .Row = .Row + 1
                                        .Col = 1
                                        .SetFocus
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicarPatrimonios
                                     End If
                              End Select
                         Case vbKeyBack
                              If .Col = 1 Or .Col = 2 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridReplicarPatrimonios
                                    .Text = Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 1 Or .Col = 2 Then .Text = .Text + Chr(KeyAscii)
                          Case Else
                               If .Col = 1 Or .Col = 2 Then
                                         .Text = .Text + Chr(KeyAscii)
                               End If
                   End Select
            End With

            Exit Sub

GoMSHFDetalhes:
               MSHFlexGridReplicarPatrimonios.Col = 1: MSHFlexGridReplicarPatrimonios.Row = 1
               S_ToMarkActiveCell MSHFlexGridReplicarPatrimonios.Col, MSHFlexGridReplicarPatrimonios.Row, MSHFlexGridReplicarPatrimonios
               MSHFlexGridReplicarPatrimonios.SetFocus

               S_EndOFMessage
               Exit Sub

errMSHFlexGridValores:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
End Sub

Private Sub MSHFlexGridValores_Click()
       S_ToMarkActiveCell MSHFlexGridValores.Col, MSHFlexGridValores.Row, MSHFlexGridValores
       WhereIm = False
End Sub

Private Sub MSHFlexGridValores_KeyPress(KeyAscii As Integer)
            On Error GoTo errMSHFlexGridValores
            
            With MSHFlexGridValores
                 Select Case KeyAscii
                    Case vbKeyUp
                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                    Case vbKeyReturn
                         Select Case .Col
                                Case 1 'Dias de locação
                                     If Trim(.Text) = vbNullString Then
                                        If MsgBox("Deseja gravar os Valores?", vbInformation + vbYesNo + vbDefaultButton2, "Pedido de gravação") = vbYes Then
                                           SToSave
                                        Else
                                           .TextMatrix(.Row, 1) = vbNullString
                                           .SetFocus
                                           Exit Sub
                                        End If
                                     Else
                                        .Text = F_Zero(.Text, 2)
                                        .Col = 2
                                        .SetFocus
                                         S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                     End If
                                Case 2 'Valor
                                     If .Text = vbNullString Then
                                        S_ErroBox "Valor de Locação não pode ficar em branco.", _
                                                  "Preencha o Valor de Locação.", _
                                                  "Validação da linha da grade"
                                        .SetFocus
                                        Exit Sub
                                     End If
                                     .Text = Format(.Text, cMaskCurrency)
                                     .Col = 3
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                Case 3 'Valor adicional
                                     If .Text = vbNullString Then
                                        .Text = "0,00"
                                     End If
                                     If .TextMatrix(.Rows - 1, 1) <> vbNullString Then .AddItem vbNullString
                                     
                                     S_FlexColor RGB(193, 233, 239), RGB(255, 255, 255), MSHFlexGridValores
 
                                     .SetFocus
                                     .Row = .Rows - 1
                                     .Col = 1
                                     S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                     .SetFocus
 
                                     SLastLine MSHFlexGridValores
                              End Select
                         Case vbKeyBack
                              If .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                 If Trim(.Text) <> vbNullString Then
                                    S_ToMarkActiveCell .Col, .Row, MSHFlexGridValores
                                    .Text = vbNullString  'Left(.Text, Len(.Text) - 1)
                                 End If
                              End If
                          Case 44
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                      If KeyAscii >= 43 And KeyAscii <= 57 Then
                                         .Text = .Text + Chr(KeyAscii)
                                      End If
                               End If
                          Case Else
                               If .Col = 0 Or .Col = 1 Or .Col = 2 Or .Col = 3 Then
                                   If KeyAscii >= 43 And KeyAscii <= 57 Then
                                         .Text = .Text + Chr(KeyAscii)
                                   End If
                               End If
                   End Select
            End With

            Exit Sub

GoMSHFDetalhes:
               MSHFlexGridValores.Col = 1: MSHFlexGridValores.Row = 1
               S_ToMarkActiveCell MSHFlexGridValores.Col, MSHFlexGridValores.Row, MSHFlexGridValores
               MSHFlexGridValores.SetFocus

               S_EndOFMessage
               Exit Sub

errMSHFlexGridValores:
            S_ErroBox "Erro de digitação.", _
                      "Houve algum erro em alguma celula.  Verifique.", _
                      "Validação de Digitação."
End Sub

Private Sub MSHFlexGridValores_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyDelete Then
           If MSHFlexGridValores.Row > 0 Then
                If MsgBox("Deseja Excluir esta Forma de Pagamento ?", _
                             vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                             "Pedido de Exclusão de Preços") = vbYes Then
                   MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Row, 1) = vbNullString
                   MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Row, 2) = vbNullString
                   MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Row, 3) = vbNullString
                End If
           End If
         End If
End Sub

Private Sub MSHFlexGridValores_SelChange()
           S_ToMarkRowsActive MSHFlexGridValores.Row, MSHFlexGridValores
           MSHFlexGridValores.Col = 1
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Equipamento..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstProdutos
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Produto=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                     End With
                  End If
        S_EndOFMessage
End Sub


Private Sub TxtCST_GotFocus()
        With txtCST
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub TxtCST_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtNCM.SetFocus
End Sub

Private Sub TxtCST_LostFocus()
        txtCST.BackColor = IniColorLostFocus
End Sub

Private Sub TxtCodigo_Change()
        lSave = True: S_Buttom "IO", lSave, Me
        S_LockButton Me, True
        WhereIm = False
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
           If FProdutos("Codigo") Then
              With rstProdutos
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "Codigo='" & txtCodigo.Text & "'"
                   If Not .EOF Then SToLoad
               End With
               txtDescricaoResumida.SetFocus
           End If
       End If
End Sub

Private Function FProdutos(aField As String) As Boolean
        Dim Flag As Boolean
        Let Flag = True
        Select Case aField
               Case "Codigo"
                        If Trim(txtCodigo.Text) = vbNullString Then
                           S_ErroBox "Código não pode ficar em branco...", _
                                         "Informe o codigo do Equipamento.", _
                                         "Validação de Campos."
                           Flag = False
                        End If
               Case "Descricao"
                    If Trim(txtDescricaoResumida.Text) = vbNullString Then
                        S_ErroBox "Descrição em Branco...", _
                                  "O campo Descrição não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Unidade"
                    If comUnidade.id = 0 Then
                       S_ErroBox "Unidade de Medida não informada...", _
                                 "Informe uma Unidade de Medida cadastrada...", _
                                 "Validação de Campos."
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
                                    Case "ControlarEstoque"

        End Select

        If Not Flag Then
           Select Case aField
                    Case "Codigo": txtCodigo.SetFocus
                    Case "Descricao": txtDescricaoResumida.SetFocus
                    Case "Unidade": comUnidade.SetFocus
                    Case "NCM": txtNCM.SetFocus
                    Case "ControlarEstoque": ChkControlarEstoque.SetFocus
            End Select
        End If

        FProdutos = Flag
End Function

Private Sub txtCodigo_GotFocus()
          txtCodigo.SelLength = txtCodigo.MaxLength
          txtCodigo.BackColor = IniColorGoFocus
End Sub

Private Sub txtCodigo_LostFocus()
          txtCodigo.BackColor = IniColorLostFocus
          If Trim(txtCodigo.Text) <> vbNullString Then
              SAtualizaVisaoEstoque txtCodigo.Text
          End If
End Sub



Private Sub txtDescricaoResumida_Change()
        Me.Caption = VersaoWin & " " & txtCodigo.Text & "-" & txtDescricaoResumida.Text
        lSave = True: S_Buttom "IO", lSave, Me
        S_LockButton Me, True
End Sub

Private Sub txtDescricaoResumida_GotFocus()
        With txtDescricaoResumida
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtDescricaoResumida_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then ComboMarca.SetFocus
End Sub

Private Sub txtDescricaoResumida_LostFocus()
        txtDescricaoResumida.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstoque_GotFocus()
        With txtEstoque
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstoque_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtEstoque.Text = vbNullString Then txtEstoque.Text = 0
           SaldoEstoque
           SToSave
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
                 KeyAscii = 0
       End If
End Sub

Private Sub txtEstoque_LostFocus()
        txtEstoque.BackColor = IniColorGoFocus
End Sub


Private Sub TxtNCM_GotFocus()
        With txtNCM
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub TxtNCM_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorVendaBalcao.SetFocus
            
End Sub

Private Sub TxtNCM_LostFocus()
        txtNCM.BackColor = IniColorLostFocus
End Sub



Private Sub txtNotaFiscal_GotFocus()
        With TxtNotaFiscal
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtNotaFiscal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If TxtNotaFiscal.Text = vbNullString Then TxtNotaFiscal.Text = 1
            txtValorCompra.SetFocus
        End If
End Sub

Private Sub txtNotaFiscal_LostFocus()
        TxtNotaFiscal.BackColor = IniColorLostFocus
End Sub


Private Sub txtObservacao_GotFocus()
        With txtObservacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtPatrimonio_GotFocus()
        With txtPatrimonio
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
               If Not FVerificaPatrimonioExiste(txtPatrimonio.Text) Then
                   actDataCompra.SetFocus
               Else
                   txtPatrimonio.Text = vbNullString
                   txtPatrimonio.SetFocus
               End If
        End If
End Sub

Private Sub txtPatrimonio_LostFocus()
        txtPatrimonio.BackColor = IniColorLostFocus
        If Not FVerificaPatrimonioExiste(txtPatrimonio.Text) Then
               actDataCompra.SetFocus
        Else
               txtPatrimonio.Text = vbNullString
               txtPatrimonio.SetFocus
        End If


End Sub


Private Sub txtPeso_GotFocus()
        txtPeso.SelLength = txtPeso.MaxLength
        txtPeso.BackColor = IniColorGoFocus
        WhereIm = False
End Sub

Private Sub txtPeso_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              txtObservacao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 44 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtPeso_LostFocus()
        txtPeso.BackColor = IniColorLostFocus
        txtPeso.Text = Format(txtPeso.Text, cMaskCurrency)
End Sub

Private Sub SToLoad()
        On Error GoTo errGoSToLoad

        SToNewPatrimonio
        SToNew

        If rstProdutos.BOF Then Exit Sub
        If rstProdutos.EOF Then Exit Sub

        S_Message "Carregando informação do banco de dados..."
        
        With rstProdutos
                txtIDProduto.Text = !ID_Produto
                If Not IsNull(!Codigo) Then txtCodigo.Text = !Codigo
                If Not IsNull(!DescricaoResumida) Then txtDescricaoResumida.Text = !DescricaoResumida
                If Not IsNull(!ID_Marca) Then ComboMarca.id = !ID_Marca
                If Not IsNull(!ID_Unidade) Then comUnidade.id = !ID_Unidade
                If Not IsNull(!ID_TipoDeProduto) Then comboTipoDeProduto.id = !ID_TipoDeProduto
                If Not IsNull(!ID_LinhaDoProduto) Then ComboLinhaDoProduto.id = !ID_LinhaDoProduto
                If Not IsNull(!Peso) Then txtPeso.Text = Format(CDbl(!Peso), cMaskCurrency)
                If Not IsNull(!NCM) Then txtNCM.Text = !NCM
                If Not IsNull(!ValorVenda) Then txtValorVendaBalcao.Text = Format(!ValorVenda, cMaskCurrency)
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                If Not IsNull(!FlagControlarEstoque) Then ChkControlarEstoque.Value = IIf(!FlagControlarEstoque = True, 1, 0)
                If Not IsNull(!FlagRetornarParaManutenção) Then ChkRetornarParaManutencao.Value = IIf(!FlagRetornarParaManutenção = True, 1, 0)
                If Not IsNull(!CST) Then txtCST.Text = !CST
                If Not IsNull(!Estoque) Then txtEstoque.Text = !Estoque
                If Not IsNull(!EmObras) Then txtEmObras.Text = !EmObras
                If Not IsNull(!EmManutencao) Then txtEmManutencao.Text = !EmManutencao
                
                txtDisponivel.Text = txtEstoque.Text - txtEmObras.Text - txtEmManutencao.Text
                
                SFaixaValores txtIDProduto.Text
                
                SPatrimonio txtIDProduto.Text
                
                SAcessorios txtIDProduto.Text
                
                SEstoque txtIDProduto.Text

                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
errGoSToLoad:
        S_EndOFMessage
End Sub
Private Sub SFaixaValores(argID As Long)
        Dim rstFaixaValores As New ADODB.Recordset
        Dim cmdFaixaValores As New ADODB.Command
        
        Set cmdFaixaValores.ActiveConnection = CnnConexao
            cmdFaixaValores.CommandText = "SPReturn_FaixaValores"
        Set rstFaixaValores = cmdFaixaValores.Execute(, txtIDProduto.Text, adCmdStoredProc)
        With rstFaixaValores
              STitleValores
              Do While Not .EOF
                         MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 0) = !ID_Produto
                         MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 1) = IIf(IsNull(!Faixa), vbNullString, F_Zero(!Faixa, 2))
                         MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 2) = IIf(IsNull(!Valor), vbNullString, Format(!Valor, cMaskCurrency))
                         MSHFlexGridValores.TextMatrix(MSHFlexGridValores.Rows - 1, 3) = IIf(IsNull(!ValorAdicional), vbNullString, Format(!ValorAdicional, cMaskCurrency))
                         S_FlexGridColor MSHFlexGridValores
                         MSHFlexGridValores.AddItem vbNullString
                         .MoveNext
               Loop
               .Close
               Set rstFaixaValores = Nothing
               Set cmdFaixaValores = Nothing
         End With

End Sub
Private Sub SPatrimonio(argID As Long)
        Dim rstPatrimonio As New ADODB.Recordset
        Dim cmdPatrimonio As New ADODB.Command
        Dim intX As Integer
        
        Set cmdPatrimonio.ActiveConnection = CnnConexao
            cmdPatrimonio.CommandText = "SPReturn_ProdutosPatrimonio"
        Set rstPatrimonio = cmdPatrimonio.Execute(, txtIDProduto.Text, adCmdStoredProc)
        With rstPatrimonio
              STitlePatrimonio
              labTotalLocado.Caption = 0
              labTotalDisponivel.Caption = 0
              labTotalEmManutencao.Caption = 0
              labTotalPatrimonio.Caption = 0
              Do While Not .EOF
                        
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 0) = !ID_Patrimonio
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 1) = IIf(IsNull(!PATRIMONIO), vbNullString, !PATRIMONIO)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 2) = IIf(IsNull(!DataCompra), vbNullString, !DataCompra)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 3) = IIf(IsNull(!NotaFiscal), vbNullString, !NotaFiscal)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 4) = IIf(IsNull(!ValorCompra), vbNullString, Format(!ValorCompra, cMaskCurrency))
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 5) = IIf(IsNull(!ValorVenda), vbNullString, Format(!ValorVenda, cMaskCurrency))
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 6) = IIf(IsNull(!Deposito), vbNullString, !Deposito)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 7) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 8) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 9) = IIf(IsNull(!ID_Pedido), vbNullString, !ID_Pedido)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 10) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 11) = IIf(IsNull(!ID_Cliente), vbNullString, !ID_Cliente)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 12) = IIf(IsNull(!ID_Produto), vbNullString, !ID_Produto)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 13) = IIf(!FlagManutencao = True, 1, 0)
                       MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 14) = IIf(IsNull(!ID_Deposito), 0, !ID_Deposito)
                       S_FlexGridColor MSHFlexGridPatrimonio
                       
                       MSHFlexGridPatrimonio.AddItem vbNullString
                       If !FlagManutencao Then
                            labTotalEmManutencao.Caption = labTotalEmManutencao.Caption + 1
                       Else
                            If !Contrato = "" Or !ID_Pedido = 0 Then
                                labTotalDisponivel.Caption = labTotalDisponivel.Caption + 1
                            Else
                                labTotalLocado.Caption = labTotalLocado.Caption + 1
                            End If
                       End If
                       labTotalPatrimonio.Caption = labTotalPatrimonio.Caption + 1
                       .MoveNext
                Loop
                'labTotalDisponivel.Caption = CDbl(labTotalDisponivel.Caption) - CDbl(labTotalEmManutencao.Caption)
         End With
         txtEmObras = labTotalLocado.Caption
         txtEmManutencao.Text = labTotalEmManutencao.Caption
         txtDisponivel.Text = labTotalDisponivel.Caption

         Dim CountForColors As Integer
         Dim CountForItens As Integer
         With MSHFlexGridPatrimonio
                For CountForItens = 1 To .Rows - 1
                    If .TextMatrix(CountForItens, 1) <> "" Then
                    
                       If .TextMatrix(CountForItens, 13) = 1 Then
                            For CountForColors = 1 To .Cols - 1
                                .Row = CountForItens
                                .Col = CountForColors
                                .CellForeColor = vbRed
                            Next
                       End If
                    End If
                Next
         End With
         'Carregando Combo de Patrimonios do Equipamento
         
         SqlView = "Select Vendas_CadastroProdutosPatrimonio.ID_Patrimonio, Vendas_CadastroProdutosPatrimonio.Patrimonio "
         SqlView = SqlView & " From Vendas_CadastroProdutosPatrimonio "
         SqlView = SqlView & " Where Vendas_CadastroProdutosPatrimonio.ID_Produto = " & txtIDProduto.Text & " And Vendas_CadastroProdutosPatrimonio.FlagExclusao = False "
         SqlView = SqlView & " ORDER BY Vendas_CadastroProdutosPatrimonio.Patrimonio;"
         Set rstPatrimonio = CreateObject("ADODB.RecordSet")
         Set rstPatrimonio.ActiveConnection = CnnConexao
         rstPatrimonio.Open SqlView, , adOpenKeyset, adCmdTable
         With rstPatrimonio
                  If .RecordCount > 0 Then
                     .MoveLast: .MoveFirst
                     comFiltrarPatrimonio.DataArray = .GetRows(.RecordCount)
                  End If
                  .Close
                  Set rstPatrimonio = Nothing
          End With
End Sub

Private Sub SAcessorios(argID As Long)
        Dim rstAcessorios As New ADODB.Recordset
        Dim CmdAcessorios As New ADODB.Command
        
        Set CmdAcessorios.ActiveConnection = CnnConexao
            CmdAcessorios.CommandText = "SPReturn_ProdutosAcessorios"
        Set rstAcessorios = CmdAcessorios.Execute(, txtIDProduto.Text, adCmdStoredProc)
        With rstAcessorios
              STitleAcessorios
              Do While Not .EOF
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 0) = !ID_Componente
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                       MSHFlexGridAcessorios.TextMatrix(MSHFlexGridAcessorios.Rows - 1, 3) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                       S_FlexGridColor MSHFlexGridAcessorios
                       MSHFlexGridAcessorios.AddItem vbNullString
                         
                       .MoveNext
               Loop
               .Close
               Set rstAcessorios = Nothing
               Set CmdAcessorios = Nothing
         End With

End Sub

Private Sub SToNew()
        Dim Controles As Control
       
        On Error GoTo errGoSToNew
        S_Message "Limpando campos para novas entradas..."
        
                        For Each Controles In Me.Controls
                            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                            If TypeOf Controles Is Combo Then Controles.id = 0
                        Next
                        
                        ChkControlarEstoque.Value = 0
                        txtValorVendaBalcao.Text = 0
                        txtPeso.Text = 0
                        txtEstoque.Text = 0
                        txtEmObras.Text = 0
                        txtEmManutencao.Text = 0
                        txtDisponivel.Text = 0
                        
                        
                        'STitleEstoque
                        STitlePatrimonio
                        If Not FlagCopiandoEquipamento Then STitleAcessorios
                        If Not FlagCopiandoEquipamento Then STitleValores
                        If EmpresaCNPJ = "36.672.998/0001-18" Then labProduto(26).Caption = "Marca"
                        FlagCopiandoEquipamento = False
                        txtCodigo.SetFocus

        S_LockButton Me, False
errGoSToNew:
        S_EndOFMessage
End Sub
Private Sub SToNewPatrimonio()
        txtIDPatrimonio.Text = vbNullString
        txtPatrimonioAlugado.Text = vbNullString
        txtLinhaGridPatrimonio.Text = vbNullString
        txtPatrimonio.Text = vbNullString
        actDataCompra.Text = vbNullString
        TxtNotaFiscal.Text = vbNullString
        txtValorCompra.Text = vbNullString
        TxtValorVenda.Text = vbNullString
        ComboDeposito.id = 0
        txtSituacao.Text = vbNullString
        
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPrevious": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstProdutos, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstProdutos, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstProdutos, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstProdutos, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             If WhereIm Then
                .PassVarWhoParameters = "Vendas_CadastroComponentes|ID_Componente/Codigo/DescricaoResumida|ID_Componente/Codigo/Descricao|2|1"
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "Acessorios"
                .PassVarWhoSql = "SP_ReturnComponentes"
                
             Else
               .PassVarWhoParameters = "Vendas_CadastroProdutos|ID_Produto/Codigo/DescricaoResumida|ID_Produto/Código/Descrição|2|1"
               .PassVarWhoForm = Me.Name
               .PassVarWhoField = "Equipamentos"
               .PassVarWhoSql = "SP_ReturnEquipamentos"
             End If
             .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        On Error GoTo errGoSToExclude

        Dim Flag As Boolean

        If Trim(txtIDProduto.Text) = vbNullString Then
           S_ErroBox "Sem Equipamento ativo...", _
                     "Para poder excluir é necessário que o Equipamento esteja ativo em tela.", _
                     "Exclusão cancelada..."
           Exit Sub
        End If

        If MsgBox("Deseja realmente Excluir este Equipamento ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then GoTo GoSToExclude
        
        If Left(EmpresaNome, 6) <> "HOTPAR" Then
                Dim rstVerificaEquipamentos As New ADODB.Recordset
                Dim cmdVerificaEquipamentos As New ADODB.Command
                
                Set cmdVerificaEquipamentos.ActiveConnection = CnnConexao
                    cmdVerificaEquipamentos.CommandText = "SPReturn_VerificaSeProdutosTemMovimentacao"
                Set rstVerificaEquipamentos = cmdVerificaEquipamentos.Execute(, txtIDProduto.Text, adCmdStoredProc)
                With rstVerificaEquipamentos
                      Do While Not .EOF
                               If !ID_Equipamento = txtIDProduto.Text Then
                                    S_ErroBox "Existem Pedidos com este Equipamento...", _
                                              "Este Equipamento não pode ser Excluido", _
                                              "Exclusão cancelada..."
                                    
                                    Exit Sub
                               End If
                               .MoveNext
                       Loop
                       .Close
                       Set rstVerificaEquipamentos = Nothing
                       Set cmdVerificaEquipamentos = Nothing
                 End With
        End If
        

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_CadastroProdutos", txtIDProduto.Text, "Produto") Then
                      If F_ExcludeRegister("Vendas_CadastroProdutosPatrimonio", txtIDProduto.Text, "Produto") Then
                          MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                      Else
                          MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                      End If
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  'If EmpresaCNPJ = "21.182.022/0001-90" Then
                     CnnConexao.Execute "Delete * from Vendas_CadastroProdutos where ID_Produto = " & txtIDProduto.Text
                     CnnConexao.Execute "Delete * from Vendas_CadastroProdutosPatrimonio where ID_Produto = " & txtIDProduto.Text
                  'End If
                  rstProdutos.Close
                  SToNew
                  S_Message "Abrindo tabela Produtos..."
                            Set rstProdutos = CreateObject("ADODB.RecordSet")
                            Set rstProdutos.ActiveConnection = CnnConexao
                            rstProdutos.Open SqlViewProdutos, , adOpenKeyset, adCmdTable

GoSToExclude:
         S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
End Sub

Private Sub SToSave()
     
        On Error GoTo errGoSToSave

        Dim resposta As Boolean
        Dim CountFlexGrid As Integer

        S_Message "Consistindo dos dados para gravação..."
                    If Not FProdutos("Codigo") Then GoTo GoSToSave
                    If Not FProdutos("Descricao") Then GoTo GoSToSave
                    If Not FProdutos("Unidade") Then GoTo GoSToSave
                    If Not FProdutos("NCM") Then GoTo GoSToSave
                    If Not FProdutos("ControlarEstoque") Then GoTo GoSToSave
                    S_Message "Gravando..."
                            With rstProdutos
                                   If Trim(txtIDProduto.Text) = vbNullString Then
                                      .AddNew
                                   Else
                                       If .RecordCount > 0 Then .MoveFirst
                                       .Find "ID_Produto=" & txtIDProduto.Text
                                       If Not .EOF Then
                                          If MsgBox("Equipamento já existe. Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                       Else
                                           .AddNew
                                       End If
                                    End If

                                   'aba 0
                                   !ID_Empresa = EmpresaID
                                   !Codigo = txtCodigo.Text
                                   !DescricaoResumida = IIf(Trim(txtDescricaoResumida.Text) = vbNullString, Null, txtDescricaoResumida.Text)
                                   !ID_Marca = IIf(ComboMarca.id = 0, 0, ComboMarca.id)
                                   !ID_Unidade = IIf(comUnidade.id = 0, 0, comUnidade.id)
                                   !ID_TipoDeProduto = IIf(comboTipoDeProduto.id = 0, 0, comboTipoDeProduto.id)
                                   !ID_LinhaDoProduto = IIf(ComboLinhaDoProduto.id = 0, 0, ComboLinhaDoProduto.id)
                                   !Peso = CDbl(IIf(Trim(txtPeso.Text) = vbNullString, "0", txtPeso.Text))
                                   !CST = IIf(Trim(txtCST.Text) = vbNullString, Null, txtCST.Text)
                                   !NCM = IIf(Trim(txtNCM.Text) = vbNullString, Null, txtNCM.Text)
                                   !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                                   !ValorVenda = CDbl(IIf(Trim(txtValorVendaBalcao.Text) = vbNullString, 0, txtValorVendaBalcao.Text))
                                   !Estoque = IIf(Trim(txtEstoque.Text) = vbNullString, 0, txtEstoque.Text)
                                   !EmObras = IIf(Trim(txtEmObras.Text) = vbNullString, 0, txtEmObras.Text)
                                   !EmManutencao = IIf(Trim(txtEmManutencao.Text) = vbNullString, 0, txtEmManutencao.Text)
                                   
                                   !FlagControlarEstoque = ChkControlarEstoque.Value
                                   !FlagRetornarParaManutenção = ChkRetornarParaManutencao.Value
                                   If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                                   .Update
                                   txtIDProduto.Text = !ID_Produto
                                   .Requery
                                   
                                   'Salva Valores de Locação
                                 
                                   CnnConexao.Execute "Delete * From Vendas_CadastroProdutosFaixas " & _
                                                      "Where ID_Produto = " & txtIDProduto.Text
                                   Dim CountGrid As Integer
                                   Dim axValorAdicional As Double
                                   For CountGrid = 1 To MSHFlexGridValores.Rows - 1
                                         If MSHFlexGridValores.TextMatrix(CountGrid, 1) <> vbNullString Then
                                                        axValorAdicional = IIf(Len(Trim(MSHFlexGridValores.TextMatrix(CountGrid, 3)) = 0), 0, Replace(Replace(MSHFlexGridValores.TextMatrix(CountGrid, 3), ".", ""), ",", "."))
                                                        CnnConexao.Execute ("Insert Into Vendas_CadastroProdutosFaixas (ID_Empresa, ID_Produto, Faixa, Valor, ValorAdicional, DataCadastro) " & _
                                                                            "Values (" & EmpresaID & ", " & txtIDProduto.Text & ", " & MSHFlexGridValores.TextMatrix(CountGrid, 1) & ", " & Replace(Replace(MSHFlexGridValores.TextMatrix(CountGrid, 2), ".", ""), ",", ".") & ", " & axValorAdicional & ",'" & Date & "')")
                                         End If
                                   Next
                                   
                                   
                                   'Salva Dados do Patrimonio
                                   Dim IDPedido As Long
                                   Dim IDCliente As Long
                                   Dim Contrato As String
                                   Dim Situacao As String
                                   Dim DataCompra As String
                                   Dim NotaFiscal As String
                                   Dim Deposito As String
                                   CountGrid = 0
                                   For CountGrid = 1 To MSHFlexGridPatrimonio.Rows - 1
                                         If MSHFlexGridPatrimonio.TextMatrix(CountGrid, 0) <> vbNullString Then
                                                DataCompra = IIf(IsNull(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 2)), Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 2))
                                                NotaFiscal = IIf(IsNull(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 3)), Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 3))
                                                IDPedido = IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 9) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 9))
                                                IDCliente = IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 11) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 11))
                                                Contrato = IIf(IsNull(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 8)), Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 8))
                                                Situacao = IIf(IsNull(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 7)), Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 7)) & "'"
                                                
                                                CnnConexao.Execute ("Update Vendas_CadastroProdutosPatrimonio set " & _
                                                                    "  ID_Produto = " & txtIDProduto.Text & _
                                                                    ", Patrimonio = '" & MSHFlexGridPatrimonio.TextMatrix(CountGrid, 1) & "'" & _
                                                                    ", DataCompra = '" & DataCompra & "'" & _
                                                                    ", NotaFiscal = '" & NotaFiscal & "'" & _
                                                                    ", ValorCompra = " & Replace(Replace(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 4), ".", ""), ",", ".") & _
                                                                    ", ValorVenda = " & Replace(Replace(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 5), ".", ""), ",", ".") & _
                                                                    ", ID_Deposito = " & IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 14) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 14)) & _
                                                                    ", Situacao = '" & Situacao & _
                                                                    ", Contrato = '" & Contrato & "'" & _
                                                                    ", ID_Pedido  = " & IDPedido & _
                                                                    ", ID_Cliente = " & IDCliente & _
                                                                    " where ID_Patrimonio = " & MSHFlexGridPatrimonio.TextMatrix(CountGrid, 0))
                                         
                                         Else
                                                If MSHFlexGridPatrimonio.TextMatrix(CountGrid, 1) <> vbNullString And MSHFlexGridPatrimonio.TextMatrix(CountGrid, 2) <> vbNullString And MSHFlexGridPatrimonio.TextMatrix(CountGrid, 3) <> vbNullString And MSHFlexGridPatrimonio.TextMatrix(CountGrid, 4) <> vbNullString And MSHFlexGridPatrimonio.TextMatrix(CountGrid, 5) <> vbNullString Then
                                                                SqlView = "Insert Into Vendas_CadastroProdutosPatrimonio (ID_Empresa, ID_Produto, Patrimonio, DataCompra, NotaFiscal, ValorCompra, ValorVenda, ID_Deposito, Situacao, ID_Cliente, Contrato, ID_Pedido, DataCadastro) " & _
                                                                                    "Values (" & EmpresaID & ", " & txtIDProduto.Text & ", '" & MSHFlexGridPatrimonio.TextMatrix(CountGrid, 1) & "', '" & MSHFlexGridPatrimonio.TextMatrix(CountGrid, 2) & "', '" & MSHFlexGridPatrimonio.TextMatrix(CountGrid, 3) & "', " & Replace(Replace(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 4), ".", ""), ",", ".") & ", " & Replace(Replace(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 5), ".", ""), ",", ".") & ", " & IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 14) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 14)) & ", '" & _
                                                                                    IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 7) = "", Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 7)) & "'," & IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 10) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 10)) & ", '" & IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 8) = "", Null, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 8)) & "', " & IIf(MSHFlexGridPatrimonio.TextMatrix(CountGrid, 9) = "", 0, MSHFlexGridPatrimonio.TextMatrix(CountGrid, 9)) & ", '" & Date & "')"
                                                                                    
                                                               CnnConexao.Execute SqlView
                                                 End If
                                         End If
                                   Next
                                   
                                  'Salva Dados do Acessorios
                                   CnnConexao.Execute "Delete * From Vendas_CadastroProdutosComponentes " & _
                                                      "Where ID_Produto = " & txtIDProduto.Text
                                   
                                   CountGrid = 0
                                   For CountGrid = 1 To MSHFlexGridAcessorios.Rows - 1
                                         If MSHFlexGridAcessorios.TextMatrix(CountGrid, 0) <> vbNullString Then
                                                         CnnConexao.Execute ("Insert Into Vendas_CadastroProdutosComponentes (ID_Produto, ID_Componente, Quantidade, DataCadastro) " & _
                                                                            "Values (" & txtIDProduto.Text & ", " & MSHFlexGridAcessorios.TextMatrix(CountGrid, 0) & ", " & MSHFlexGridAcessorios.TextMatrix(CountGrid, 3) & ",'" & Date & "')")
                                                  
                                         End If
                                   Next
                                   If FlagModuloMObile Then ExportarEquipamentos
                                   txtAutomatico.Text = txtIDProduto.Text
                         End With

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_ErroBox "Erro ao salvar equipamento.", _
                  "Verifique se há dados incompativeis.", _
                  "Validação de Dados"
End Sub
Private Sub StosavePatrimonio()
        On Error GoTo ErrorStosavePatrimonio
                     With rstProdutos
                            .AddNew
                            !ID_Empresa = EmpresaID
                            !Codigo = txtCodigo.Text
                            !DescricaoResumida = IIf(Trim(txtDescricaoResumida.Text) = vbNullString, Null, txtDescricaoResumida.Text)
                            !ID_Marca = IIf(ComboMarca.id = 0, 0, ComboMarca.id)
                            !ID_Unidade = IIf(comUnidade.id = 0, 0, comUnidade.id)
                            !ID_TipoDeProduto = IIf(comboTipoDeProduto.id = 0, 0, comboTipoDeProduto.id)
                            !ID_LinhaDoProduto = IIf(ComboLinhaDoProduto.id = 0, 0, ComboLinhaDoProduto.id)
                            !Peso = CDbl(IIf(Trim(txtPeso.Text) = vbNullString, "0", txtPeso.Text))
                            !CST = IIf(Trim(txtCST.Text) = vbNullString, Null, txtCST.Text)
                            !NCM = IIf(Trim(txtNCM.Text) = vbNullString, Null, txtNCM.Text)
                            !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                            !Estoque = IIf(Trim(txtEstoque.Text) = vbNullString, 0, txtEstoque.Text)
                            !EmObras = IIf(Trim(txtEmObras.Text) = vbNullString, 0, txtEmObras.Text)
                            !EmManutencao = IIf(Trim(txtEmManutencao.Text) = vbNullString, 0, txtEmManutencao.Text)
                            
                            !FlagControlarEstoque = ChkControlarEstoque.Value
                            !FlagRetornarParaManutenção = ChkRetornarParaManutencao.Value
                            If Not IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            txtIDProduto.Text = !ID_Produto
                            .Requery
                      End With
                      Exit Sub
                      
ErrorStosavePatrimonio:
            S_ErroBox "Erro ao salvar equipamento.", _
                      "Verifique se há dados incompativeis.", _
                      "Validação de Dados"
End Sub
Private Sub SToSaveReplicarPatrimonio()
    

         
        Dim CountGrid As Integer
        For CountGrid = 1 To MSHFlexGridReplicarPatrimonios.Rows - 1
              MSHFlexGridReplicarPatrimonios.Row = CountGrid
              If Not FVerificaPatrimonioExiste(MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 1)) Then
                    If MSHFlexGridReplicarPatrimonios.TextMatrix(CountGrid, 1) <> vbNullString Then
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 1) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 1)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 2) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 3)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 3) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 2)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 4) = Format(MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 4), cMaskCurrency)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 5) = Format(MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 5), cMaskCurrency)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 6) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 6)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 7) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 7)
                             MSHFlexGridPatrimonio.TextMatrix(MSHFlexGridPatrimonio.Rows - 1, 14) = MSHFlexGridReplicarPatrimonios.TextMatrix(MSHFlexGridReplicarPatrimonios.Row, 8)
                             MSHFlexGridPatrimonio.AddItem vbNullString
                    End If
               End If
        Next
        FrameReplicarPatrimonio.Visible = False
        txtPatrimonio.SetFocus
End Sub
Private Sub txtSituacao_GotFocus()
          With txtSituacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtSituacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then CmdPatrimonios(0).SetFocus
End Sub

Private Sub txtSituacao_LostFocus()
        txtSituacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorCompra_GotFocus()
        With txtValorCompra
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtValorCompra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If txtValorCompra.Text = vbNullString Then txtValorCompra.Text = 0
                txtValorCompra.Text = Format(txtValorCompra.Text, cMaskCurrency)
                TxtValorVenda.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorCompra_LostFocus()
        txtValorCompra.BackColor = IniColorLostFocus
End Sub

Private Sub TxtValorVenda_GotFocus()
        With TxtValorVenda
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub TxtValorVenda_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If TxtValorVenda.Text = vbNullString Then TxtValorVenda.Text = 0
                TxtValorVenda.Text = Format(TxtValorVenda.Text, cMaskCurrency)
                ComboDeposito.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub TxtValorVenda_LostFocus()
        TxtValorVenda.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorVendaBalcao_GotFocus()
        With txtValorVendaBalcao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
        WhereIm = False
End Sub

Private Sub txtValorVendaBalcao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If txtValorVendaBalcao.Text = vbNullString Then txtValorVendaBalcao.Text = 0
                txtValorVendaBalcao.Text = Format(txtValorVendaBalcao.Text, cMaskCurrency)
                txtPeso.SetFocus
                
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorVendaBalcao_LostFocus()
          txtValorVendaBalcao.BackColor = IniColorLostFocus
End Sub
