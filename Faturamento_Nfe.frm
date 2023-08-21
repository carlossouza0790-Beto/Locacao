VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{F454059D-91FE-11D2-8865-AD1268A0A52F}#1.1#0"; "ActiveDate.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form FaturamentoNfe 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Emissão Nfe"
   ClientHeight    =   8040
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14325
   Icon            =   "Faturamento_Nfe.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   14325
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameCartaCorrecao 
      Caption         =   "Carta de Correção"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   6735
      Left            =   120
      TabIndex        =   192
      Top             =   10500
      Visible         =   0   'False
      Width           =   14055
      Begin VB.TextBox txtTextoCorrecao 
         Appearance      =   0  'Flat
         Height          =   975
         Left            =   240
         TabIndex        =   196
         ToolTipText     =   "Informe a correção a ser efetuada na Nota Fiscal"
         Top             =   2040
         Width           =   12855
      End
      Begin VB.Frame Frame19 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   975
         Left            =   240
         TabIndex        =   193
         Top             =   480
         Width           =   12855
         Begin VB.TextBox txtNotaCorrigida 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000000&
            Height          =   315
            Left            =   1920
            TabIndex        =   194
            Top             =   480
            Width           =   8175
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Chave de Acesso da Nf-e"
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
            Index           =   24
            Left            =   1920
            TabIndex        =   195
            Top             =   240
            Width           =   2535
         End
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   6
         Left            =   9240
         TabIndex        =   197
         ToolTipText     =   "Enviar correção"
         Top             =   5520
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1508
         Caption         =   "Enviar Correção"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Faturamento_Nfe.frx":0C9A
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   11
         Left            =   11640
         TabIndex        =   198
         ToolTipText     =   "Sair da Correção"
         Top             =   5520
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   1508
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
         Picture         =   "Faturamento_Nfe.frx":0ECB
         BackColor       =   14215660
         ForeColor       =   8388608
      End
      Begin VB.Label LabelEstoque 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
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
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   25
         Left            =   240
         TabIndex        =   203
         Top             =   1680
         Width           =   960
      End
      Begin VB.Label Label1 
         Caption         =   $"Faturamento_Nfe.frx":10BF
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   202
         Top             =   3600
         Width           =   12855
      End
      Begin VB.Label Label2 
         Caption         =   $"Faturamento_Nfe.frx":11B5
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   201
         Top             =   4320
         Width           =   12255
      End
      Begin VB.Label Label3 
         Caption         =   "II - a correcao de dados cadastrais que implique mudanca do remetente ou do destinatario;"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   200
         Top             =   5040
         Width           =   12255
      End
      Begin VB.Label Label4 
         Caption         =   "III - a data de emissao ou de saida."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   199
         Top             =   5520
         Width           =   11175
      End
   End
   Begin TabDlg.SSTab SSTabNotasFiscais 
      Height          =   7215
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14295
      _ExtentX        =   25215
      _ExtentY        =   12726
      _Version        =   393216
      Tabs            =   8
      TabsPerRow      =   8
      TabHeight       =   520
      BackColor       =   16777215
      ForeColor       =   8421504
      TabCaption(0)   =   "Dados Nfe"
      TabPicture(0)   =   "Faturamento_Nfe.frx":1255
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Line1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Destinatário"
      TabPicture(1)   =   "Faturamento_Nfe.frx":1271
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Produtos/Serviços"
      TabPicture(2)   =   "Faturamento_Nfe.frx":128D
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame6"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Totais"
      TabPicture(3)   =   "Faturamento_Nfe.frx":12A9
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame7"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Transporte"
      TabPicture(4)   =   "Faturamento_Nfe.frx":12C5
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Frame9"
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "Cobrança"
      TabPicture(5)   =   "Faturamento_Nfe.frx":12E1
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Frame11"
      Tab(5).Control(0).Enabled=   0   'False
      Tab(5).Control(1)=   "FrameDuplicata"
      Tab(5).Control(1).Enabled=   0   'False
      Tab(5).ControlCount=   2
      TabCaption(6)   =   "Informações Adicionais"
      TabPicture(6)   =   "Faturamento_Nfe.frx":12FD
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "Frame14"
      Tab(6).ControlCount=   1
      TabCaption(7)   =   "Status"
      TabPicture(7)   =   "Faturamento_Nfe.frx":1319
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Frame2"
      Tab(7).ControlCount=   1
      Begin VB.Frame FrameDuplicata 
         Caption         =   "Duplicata"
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
         Height          =   3735
         Left            =   -74520
         TabIndex        =   208
         Top             =   3240
         Width           =   13335
         Begin VB.TextBox txtValorDuplicata4 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   12
            TabIndex        =   216
            Tag             =   "C"
            Top             =   2640
            Width           =   1695
         End
         Begin VB.TextBox txtParcelaDuplicata4 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   12
            TabIndex        =   215
            Tag             =   "C"
            Top             =   2640
            Width           =   1455
         End
         Begin VB.TextBox txtValorDuplicata3 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   12
            TabIndex        =   214
            Tag             =   "C"
            Top             =   1920
            Width           =   1695
         End
         Begin VB.TextBox txtParcelaDuplicata3 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   12
            TabIndex        =   213
            Tag             =   "C"
            Top             =   1920
            Width           =   1455
         End
         Begin VB.TextBox txtValorDuplicata2 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   12
            TabIndex        =   212
            Tag             =   "C"
            Top             =   1200
            Width           =   1695
         End
         Begin VB.TextBox txtParcelaDuplicata2 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   12
            TabIndex        =   211
            Tag             =   "C"
            Top             =   1200
            Width           =   1455
         End
         Begin VB.TextBox txtValorDuplicata1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   8280
            MaxLength       =   12
            TabIndex        =   210
            Tag             =   "C"
            Top             =   480
            Width           =   1695
         End
         Begin VB.TextBox txtParcelaDuplicata1 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   3000
            MaxLength       =   12
            TabIndex        =   209
            Tag             =   "C"
            Top             =   480
            Width           =   1455
         End
         Begin rdActiveDate.ActiveDate ActVencimentoDuplicata1 
            Height          =   315
            Left            =   5400
            TabIndex        =   217
            Top             =   480
            Width           =   1815
            _ExtentX        =   3201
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
         Begin rdActiveDate.ActiveDate ActVencimentoDuplicata2 
            Height          =   315
            Left            =   5400
            TabIndex        =   218
            Top             =   1200
            Width           =   1815
            _ExtentX        =   3201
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
         Begin rdActiveDate.ActiveDate ActVencimentoDuplicata3 
            Height          =   315
            Left            =   5400
            TabIndex        =   219
            Top             =   1920
            Width           =   1815
            _ExtentX        =   3201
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
         Begin rdActiveDate.ActiveDate ActVencimentoDuplicata4 
            Height          =   315
            Left            =   5400
            TabIndex        =   220
            Top             =   2640
            Width           =   1815
            _ExtentX        =   3201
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
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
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
            Left            =   8280
            TabIndex        =   232
            Top             =   2400
            Width           =   495
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento"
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
            Left            =   5400
            TabIndex        =   231
            Top             =   2400
            Width           =   1155
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Parcela"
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
            Left            =   3000
            TabIndex        =   230
            Top             =   2400
            Width           =   720
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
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
            Left            =   8280
            TabIndex        =   229
            Top             =   1680
            Width           =   495
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento"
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
            Left            =   5400
            TabIndex        =   228
            Top             =   1680
            Width           =   1155
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Parcela"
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
            Left            =   3000
            TabIndex        =   227
            Top             =   1680
            Width           =   720
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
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
            Left            =   8280
            TabIndex        =   226
            Top             =   960
            Width           =   495
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento"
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
            Left            =   5400
            TabIndex        =   225
            Top             =   960
            Width           =   1155
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Parcela"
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
            Left            =   3000
            TabIndex        =   224
            Top             =   960
            Width           =   720
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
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
            Left            =   8280
            TabIndex        =   223
            Top             =   240
            Width           =   495
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento"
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
            Left            =   5400
            TabIndex        =   222
            Top             =   240
            Width           =   1155
         End
         Begin VB.Label labEmpresa 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            BackStyle       =   0  'Transparent
            Caption         =   "Parcela"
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
            Left            =   3000
            TabIndex        =   221
            Top             =   240
            Width           =   720
         End
      End
      Begin VB.Frame Frame2 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   139
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame3 
            Caption         =   "Processamento da Nfe"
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
            Height          =   2775
            Left            =   240
            TabIndex        =   140
            Top             =   480
            Width           =   13455
            Begin VB.Label LblProtocoloCancelamento 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Protocolo Cancelamento"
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
               Left            =   3120
               TabIndex        =   185
               Top             =   2280
               Width           =   2670
            End
            Begin VB.Label LabelProtocoloCancelamento 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Protocolo de Cancelamento"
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
               Left            =   240
               TabIndex        =   184
               Top             =   2280
               Width           =   2715
            End
            Begin VB.Label LblProtocolo 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Protocolo"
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
               Left            =   1920
               TabIndex        =   181
               Top             =   1200
               Width           =   1035
            End
            Begin VB.Label LblChave 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Chave"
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
               Left            =   1920
               TabIndex        =   180
               Top             =   1680
               Width           =   690
            End
            Begin VB.Label LblStatus 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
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
               Left            =   1920
               TabIndex        =   179
               Top             =   720
               Width           =   705
            End
            Begin VB.Label LblProtocoloNfe 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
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
               Left            =   2160
               TabIndex        =   147
               Top             =   1200
               Width           =   75
            End
            Begin VB.Label LblChaveNfe 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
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
               Left            =   2160
               TabIndex        =   146
               Top             =   1680
               Width           =   75
            End
            Begin VB.Label LblStatusNfe 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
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
               Left            =   2160
               TabIndex        =   145
               Top             =   720
               Width           =   75
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Chave"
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
               Left            =   360
               TabIndex        =   143
               Top             =   1680
               Width           =   615
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Protocolo"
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
               Left            =   360
               TabIndex        =   142
               Top             =   1200
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Status"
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
               Left            =   360
               TabIndex        =   141
               Top             =   720
               Width           =   660
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   735
            Index           =   12
            Left            =   480
            TabIndex        =   144
            ToolTipText     =   "Pesquisa"
            Top             =   3360
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   1296
            Caption         =   "Baixar Danfe"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "Faturamento_Nfe.frx":1335
            BackColor       =   14215660
         End
      End
      Begin VB.Frame Frame14 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   134
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame18 
            Caption         =   "Incluir Dados da Nf-e Referenciada"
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
            Height          =   975
            Left            =   360
            TabIndex        =   189
            Top             =   5640
            Width           =   13455
            Begin VB.TextBox txtNotaReferenciada 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00808080&
               Height          =   315
               Left            =   2880
               TabIndex        =   191
               Top             =   480
               Width           =   8175
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Chave de Acesso da Nf-e"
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
               Left            =   2880
               TabIndex        =   190
               Top             =   240
               Width           =   2535
            End
         End
         Begin VB.Frame Frame15 
            Caption         =   "Informações Complementares  de interesse do Contribuinte"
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
            Height          =   2535
            Left            =   360
            TabIndex        =   137
            Top             =   360
            Width           =   13455
            Begin VB.TextBox txtInformacoesComplementaresContribuinte 
               Height          =   2175
               Left            =   120
               MultiLine       =   -1  'True
               TabIndex        =   138
               Top             =   240
               Width           =   13095
            End
         End
         Begin VB.Frame Frame16 
            Caption         =   "Informações Complementares  de interesse do Fisco"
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
            Height          =   2775
            Left            =   360
            TabIndex        =   135
            Top             =   2880
            Width           =   13455
            Begin VB.TextBox txtInformacoesComplementaresFisco 
               Height          =   2415
               Left            =   120
               MultiLine       =   -1  'True
               TabIndex        =   136
               Top             =   240
               Width           =   13095
            End
         End
      End
      Begin VB.Frame Frame11 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   124
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame12 
            Caption         =   "Fatura"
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
            Height          =   2655
            Left            =   360
            TabIndex        =   125
            Top             =   120
            Width           =   13335
            Begin VB.TextBox txtNumeroFatura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   1560
               MaxLength       =   12
               TabIndex        =   129
               Top             =   960
               Width           =   1815
            End
            Begin VB.TextBox txtValorOriginalFatura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   3960
               MaxLength       =   12
               TabIndex        =   128
               Top             =   960
               Width           =   1815
            End
            Begin VB.TextBox txtValorDescontoFatura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6360
               MaxLength       =   12
               TabIndex        =   127
               Top             =   960
               Width           =   1815
            End
            Begin VB.TextBox txtValorLiquidoFatura 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   8880
               MaxLength       =   12
               TabIndex        =   126
               Top             =   960
               Width           =   1815
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Numero da Fatura"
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
               Index           =   79
               Left            =   1560
               TabIndex        =   133
               Top             =   720
               Width           =   1770
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Original"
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
               Index           =   80
               Left            =   3960
               TabIndex        =   132
               Top             =   720
               Width           =   1290
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Desconto"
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
               Index           =   81
               Left            =   6360
               TabIndex        =   131
               Top             =   720
               Width           =   1500
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Liquido"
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
               Index           =   82
               Left            =   8880
               TabIndex        =   130
               Top             =   720
               Width           =   1245
            End
         End
      End
      Begin VB.Frame Frame9 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   101
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame10 
            Caption         =   "Transportador"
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
            Height          =   5175
            Left            =   960
            TabIndex        =   102
            Top             =   1440
            Width           =   12135
            Begin VB.TextBox txtEstadoTransportadora 
               Height          =   315
               Left            =   4560
               MaxLength       =   12
               TabIndex        =   149
               Top             =   1680
               Width           =   735
            End
            Begin VB.TextBox txtPlacaVeiculo 
               Height          =   315
               Left            =   2760
               MaxLength       =   12
               TabIndex        =   110
               Top             =   1680
               Width           =   1455
            End
            Begin VB.TextBox txtCodigoANTT 
               Height          =   315
               Left            =   6120
               MaxLength       =   12
               TabIndex        =   109
               Top             =   1680
               Width           =   3135
            End
            Begin VB.TextBox txtQuantidadeVolumes 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   2760
               MaxLength       =   12
               TabIndex        =   108
               Top             =   2520
               Width           =   3135
            End
            Begin VB.TextBox txtEspecie 
               Height          =   315
               Left            =   6120
               MaxLength       =   12
               TabIndex        =   107
               Top             =   2520
               Width           =   3135
            End
            Begin VB.TextBox txtMarca 
               Height          =   315
               Left            =   2760
               MaxLength       =   12
               TabIndex        =   106
               Top             =   3360
               Width           =   3135
            End
            Begin VB.TextBox txtNumeracao 
               Height          =   315
               Left            =   6120
               MaxLength       =   12
               TabIndex        =   105
               Top             =   3360
               Width           =   3135
            End
            Begin VB.TextBox txtPesoLiquido 
               Height          =   315
               Left            =   2760
               MaxLength       =   12
               TabIndex        =   104
               Top             =   4200
               Width           =   3135
            End
            Begin VB.TextBox txtPesoBruto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6120
               MaxLength       =   12
               TabIndex        =   103
               Top             =   4200
               Width           =   3135
            End
            Begin SimpleCombo.Combo cboTransportadora 
               Height          =   315
               Left            =   2760
               TabIndex        =   111
               Top             =   840
               Width           =   6135
               _ExtentX        =   10821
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
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Transportadora"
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
               Index           =   69
               Left            =   2760
               TabIndex        =   121
               Top             =   600
               Width           =   1515
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Placa"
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
               Index           =   70
               Left            =   2760
               TabIndex        =   120
               Top             =   1440
               Width           =   525
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "UF"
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
               Index           =   71
               Left            =   4560
               TabIndex        =   119
               Top             =   1440
               Width           =   255
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Codigo ANTT"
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
               Index           =   72
               Left            =   6120
               TabIndex        =   118
               Top             =   1440
               Width           =   1275
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Quantidade Volumes"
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
               Index           =   73
               Left            =   2760
               TabIndex        =   117
               Top             =   2280
               Width           =   2010
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Espécie"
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
               Index           =   74
               Left            =   6120
               TabIndex        =   116
               Top             =   2280
               Width           =   750
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Marca"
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
               Index           =   75
               Left            =   2760
               TabIndex        =   115
               Top             =   3120
               Width           =   600
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Numeração"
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
               Index           =   76
               Left            =   6120
               TabIndex        =   114
               Top             =   3120
               Width           =   1095
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Peso Liquido (Kg)"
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
               Index           =   77
               Left            =   2760
               TabIndex        =   113
               Top             =   3960
               Width           =   1710
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Peso Bruto (Kg)"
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
               Index           =   78
               Left            =   6120
               TabIndex        =   112
               Top             =   3960
               Width           =   1560
            End
         End
         Begin SimpleCombo.Combo cboModalidadeFrete 
            Height          =   315
            Left            =   1080
            TabIndex        =   122
            Top             =   840
            Width           =   6015
            _ExtentX        =   10610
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
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Modalidade do Frete"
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
            Index           =   68
            Left            =   1080
            TabIndex        =   123
            Top             =   600
            Width           =   2010
         End
      End
      Begin VB.Frame Frame7 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   67
         Top             =   360
         Width           =   14055
         Begin VB.TextBox txtBaseCalculoReduzidaICMS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   9600
            MaxLength       =   12
            TabIndex        =   205
            Top             =   4440
            Width           =   2175
         End
         Begin VB.TextBox txtReducaoBaseCalculoICMS 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6720
            MaxLength       =   12
            TabIndex        =   204
            Top             =   4440
            Width           =   2175
         End
         Begin VB.TextBox txtBaseCalculoIcms 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1200
            MaxLength       =   12
            TabIndex        =   86
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox txtTotalIcms 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3960
            MaxLength       =   12
            TabIndex        =   85
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox txtBaseCalculoST 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   6720
            MaxLength       =   12
            TabIndex        =   84
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox txtIcmsST 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   9480
            MaxLength       =   12
            TabIndex        =   83
            Top             =   960
            Width           =   2175
         End
         Begin VB.TextBox txtTotalIS 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   1200
            MaxLength       =   12
            TabIndex        =   82
            Top             =   2160
            Width           =   2175
         End
         Begin VB.TextBox txtTotalIPI 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   3960
            MaxLength       =   12
            TabIndex        =   81
            Top             =   2160
            Width           =   2175
         End
         Begin VB.TextBox txtTotalPIS 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   6720
            MaxLength       =   12
            TabIndex        =   80
            Top             =   2160
            Width           =   2175
         End
         Begin VB.TextBox txtTotalCofins 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   9480
            MaxLength       =   12
            TabIndex        =   79
            Top             =   2160
            Width           =   2175
         End
         Begin VB.TextBox txtTotalFrete 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1200
            MaxLength       =   12
            TabIndex        =   78
            Top             =   3240
            Width           =   2175
         End
         Begin VB.TextBox txtTotalSeguro 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3960
            MaxLength       =   12
            TabIndex        =   77
            Top             =   3240
            Width           =   2175
         End
         Begin VB.TextBox txtTotalDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   6720
            MaxLength       =   12
            TabIndex        =   76
            Top             =   3240
            Width           =   2175
         End
         Begin VB.TextBox txtTotalOutrasDespesas 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   9600
            MaxLength       =   12
            TabIndex        =   75
            Top             =   3240
            Width           =   2175
         End
         Begin VB.TextBox txtTotalBaseISSQN 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   1200
            MaxLength       =   12
            TabIndex        =   74
            Top             =   4440
            Width           =   2175
         End
         Begin VB.TextBox txtTotalISSQN 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   3960
            MaxLength       =   12
            TabIndex        =   73
            Top             =   4440
            Width           =   2175
         End
         Begin VB.Frame Frame8 
            Caption         =   "Totais"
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
            Height          =   1455
            Left            =   1200
            TabIndex        =   68
            Top             =   5160
            Width           =   10695
            Begin VB.TextBox txtTotalProdutos 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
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
               Left            =   2640
               MaxLength       =   12
               TabIndex        =   70
               Top             =   840
               Width           =   2175
            End
            Begin VB.TextBox txtTotalNota 
               Alignment       =   1  'Right Justify
               Enabled         =   0   'False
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
               Left            =   5400
               MaxLength       =   12
               TabIndex        =   69
               Top             =   840
               Width           =   2175
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Total Produtos"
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
               Index           =   66
               Left            =   2640
               TabIndex        =   72
               Top             =   600
               Width           =   1455
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Total Nota Fiscal"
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
               Index           =   67
               Left            =   5400
               TabIndex        =   71
               Top             =   600
               Width           =   1680
            End
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "BC ICMS Reduzida"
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
            Left            =   9600
            TabIndex        =   207
            Top             =   4200
            Width           =   1785
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Redução BC ICMS"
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
            Left            =   6720
            TabIndex        =   206
            Top             =   4200
            Width           =   1755
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Base de Calculo ICMS"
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
            Index           =   52
            Left            =   1200
            TabIndex        =   100
            Top             =   720
            Width           =   2145
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total ICMS"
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
            Index           =   53
            Left            =   3960
            TabIndex        =   99
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Base de Calculo  ST"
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
            Index           =   54
            Left            =   6720
            TabIndex        =   98
            Top             =   720
            Width           =   1980
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total ICMS ST"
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
            Index           =   55
            Left            =   9480
            TabIndex        =   97
            Top             =   720
            Width           =   1440
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total IS"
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
            Index           =   56
            Left            =   1200
            TabIndex        =   96
            Top             =   1920
            Width           =   795
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total IPI"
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
            Index           =   57
            Left            =   3960
            TabIndex        =   95
            Top             =   1920
            Width           =   855
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total PIS"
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
            Index           =   58
            Left            =   6720
            TabIndex        =   94
            Top             =   1920
            Width           =   915
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Cofins"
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
            Index           =   59
            Left            =   9480
            TabIndex        =   93
            Top             =   1920
            Width           =   1185
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Frete"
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
            Index           =   60
            Left            =   1200
            TabIndex        =   92
            Top             =   3000
            Width           =   1110
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Seguro"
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
            Index           =   61
            Left            =   3960
            TabIndex        =   91
            Top             =   3000
            Width           =   1275
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Desconto"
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
            Index           =   62
            Left            =   6720
            TabIndex        =   90
            Top             =   3000
            Width           =   1515
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Outras Despesas"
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
            Index           =   63
            Left            =   9480
            TabIndex        =   89
            Top             =   3000
            Width           =   1665
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Base Calculo ISSQN"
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
            Index           =   64
            Left            =   1200
            TabIndex        =   88
            Top             =   4200
            Width           =   1950
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Total ISSQN"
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
            Index           =   65
            Left            =   3960
            TabIndex        =   87
            Top             =   4200
            Width           =   1215
         End
      End
      Begin VB.Frame Frame6 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   65
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame17 
            Height          =   3015
            Left            =   120
            TabIndex        =   153
            Top             =   360
            Width           =   13740
            Begin VB.TextBox txtLinha 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   12840
               MaxLength       =   12
               TabIndex        =   178
               Top             =   240
               Visible         =   0   'False
               Width           =   735
            End
            Begin VB.TextBox txtValorTotalProduto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   11760
               Locked          =   -1  'True
               MaxLength       =   12
               TabIndex        =   162
               Top             =   1440
               Width           =   1575
            End
            Begin VB.TextBox txtQuantidadeProduto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6000
               MaxLength       =   12
               TabIndex        =   161
               Top             =   1440
               Width           =   1575
            End
            Begin VB.TextBox txtValorUnitarioProduto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   7920
               MaxLength       =   12
               TabIndex        =   160
               Top             =   1440
               Width           =   1575
            End
            Begin VB.TextBox txtNCM 
               Height          =   315
               Left            =   4080
               TabIndex        =   159
               Top             =   1440
               Width           =   1575
            End
            Begin VB.TextBox txtDescricaoProduto 
               Height          =   315
               Left            =   4080
               TabIndex        =   158
               Top             =   600
               Width           =   9255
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
               Left            =   3720
               TabIndex        =   157
               Tag             =   "Pesquisar Equipamentos"
               Top             =   600
               Width           =   375
            End
            Begin VB.TextBox txtProduto 
               Height          =   315
               Left            =   2160
               MaxLength       =   12
               TabIndex        =   156
               Top             =   600
               Width           =   1575
            End
            Begin VB.TextBox txtUnidadeComercial 
               Height          =   315
               Left            =   2160
               TabIndex        =   155
               Top             =   1440
               Width           =   1575
            End
            Begin VB.TextBox txtValorDescontoProduto 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   9840
               MaxLength       =   12
               TabIndex        =   154
               Top             =   1440
               Width           =   1575
            End
            Begin SimpleCombo.Combo CboCFOP 
               Height          =   315
               Left            =   240
               TabIndex        =   163
               Top             =   1440
               Width           =   1815
               _ExtentX        =   3201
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
               Height          =   735
               Index           =   8
               Left            =   11640
               TabIndex        =   164
               ToolTipText     =   "Excluir Equipamento Selecionado"
               Top             =   2040
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   1296
               Caption         =   "Remover"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Picture         =   "Faturamento_Nfe.frx":1532
               BackColor       =   14215660
            End
            Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
               Height          =   735
               Index           =   7
               Left            =   9960
               TabIndex        =   165
               ToolTipText     =   "Adicionar ou Alterar Equipamento"
               Top             =   2040
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   1296
               Caption         =   "Gravar"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Picture         =   "Faturamento_Nfe.frx":1719
               BackColor       =   14215660
            End
            Begin SimpleCombo.Combo CboPesquisar 
               Height          =   315
               Left            =   240
               TabIndex        =   186
               Top             =   600
               Width           =   1815
               _ExtentX        =   3201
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
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Pesquisar"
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
               Left            =   240
               TabIndex        =   187
               Top             =   360
               Width           =   930
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vr. Total "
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
               Index           =   51
               Left            =   11760
               TabIndex        =   174
               Top             =   1200
               Width           =   945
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
               Index           =   50
               Left            =   6000
               TabIndex        =   173
               Top             =   1200
               Width           =   555
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vlr. Unitario"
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
               Index           =   49
               Left            =   7920
               TabIndex        =   172
               Top             =   1200
               Width           =   1155
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Unidade "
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
               Index           =   43
               Left            =   2160
               TabIndex        =   171
               Top             =   1200
               Width           =   855
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "CFOP"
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
               Index           =   42
               Left            =   240
               TabIndex        =   170
               Top             =   1200
               Width           =   525
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "NCM"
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
               Index           =   36
               Left            =   4080
               TabIndex        =   169
               Top             =   1200
               Width           =   435
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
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
               Index           =   35
               Left            =   4080
               TabIndex        =   168
               Top             =   360
               Width           =   960
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Codigo Produto"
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
               Index           =   34
               Left            =   2160
               TabIndex        =   167
               Top             =   360
               Width           =   1500
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Vlr. Desconto"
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
               Left            =   9840
               TabIndex        =   166
               Top             =   1200
               Width           =   1335
            End
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridProdutos 
            Height          =   3015
            Left            =   120
            TabIndex        =   66
            ToolTipText     =   "Clique 2 vezes para carregar dados do produto."
            Top             =   3600
            Width           =   13740
            _ExtentX        =   24236
            _ExtentY        =   5318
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
      End
      Begin VB.Frame Frame4 
         Height          =   6735
         Left            =   -74880
         TabIndex        =   33
         Top             =   360
         Width           =   14055
         Begin VB.Frame Frame5 
            Caption         =   "Endereço"
            Enabled         =   0   'False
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
            Height          =   3375
            Left            =   600
            TabIndex        =   41
            Top             =   3000
            Width           =   12735
            Begin VB.TextBox txtPaisCliente 
               Enabled         =   0   'False
               Height          =   315
               Left            =   9000
               TabIndex        =   49
               Top             =   2160
               Width           =   3615
            End
            Begin VB.TextBox txtEstadoCliente 
               Enabled         =   0   'False
               Height          =   315
               Left            =   7560
               TabIndex        =   48
               Top             =   2160
               Width           =   855
            End
            Begin VB.TextBox txtCidadeCliente 
               Enabled         =   0   'False
               Height          =   315
               Left            =   240
               TabIndex        =   47
               Top             =   2160
               Width           =   7095
            End
            Begin VB.TextBox txtTelefoneCliente 
               BackColor       =   &H00FFFFFF&
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   10440
               TabIndex        =   46
               Top             =   1440
               Width           =   2175
            End
            Begin VB.TextBox txtBairroCliente 
               Enabled         =   0   'False
               Height          =   315
               Left            =   4440
               TabIndex        =   45
               Top             =   1440
               Width           =   3975
            End
            Begin VB.TextBox txtComplementoCliente 
               Enabled         =   0   'False
               Height          =   315
               Left            =   240
               TabIndex        =   44
               Top             =   1440
               Width           =   3975
            End
            Begin VB.TextBox txtLogradouroCliente 
               BackColor       =   &H00FFFFFF&
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   240
               TabIndex        =   43
               Top             =   720
               Width           =   8175
            End
            Begin VB.TextBox txtNumeroCliente 
               BackColor       =   &H00FFFFFF&
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   9000
               TabIndex        =   42
               Top             =   720
               Width           =   1215
            End
            Begin MSMask.MaskEdBox MaskCepCliente 
               Height          =   300
               Left            =   9000
               TabIndex        =   50
               Top             =   1440
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   529
               _Version        =   393216
               Enabled         =   0   'False
               MaxLength       =   9
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Mask            =   "#####-###"
               PromptChar      =   "_"
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "País"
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
               Left            =   9000
               TabIndex        =   59
               Top             =   1920
               Width           =   390
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "UF"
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
               Index           =   29
               Left            =   7560
               TabIndex        =   58
               Top             =   1920
               Width           =   255
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Cidade"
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
               Index           =   30
               Left            =   240
               TabIndex        =   57
               Top             =   1920
               Width           =   660
            End
            Begin VB.Label labEmpresa 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Telefone"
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
               Left            =   10440
               TabIndex        =   56
               Top             =   1200
               Width           =   855
            End
            Begin VB.Label labEmpresa 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Cep:"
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
               Left            =   9000
               TabIndex        =   55
               Top             =   1200
               Width           =   465
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Bairro"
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
               Index           =   31
               Left            =   4440
               TabIndex        =   54
               Top             =   1200
               Width           =   555
            End
            Begin VB.Label LabelEstoque 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H8000000B&
               BackStyle       =   0  'Transparent
               Caption         =   "Complemento"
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
               Index           =   33
               Left            =   240
               TabIndex        =   53
               Top             =   1200
               Width           =   1320
            End
            Begin VB.Label labEmpresa 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Logradouro"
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
               Left            =   240
               TabIndex        =   52
               Top             =   480
               Width           =   1095
            End
            Begin VB.Label labEmpresa 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0C0C0&
               BackStyle       =   0  'Transparent
               Caption         =   "Numero"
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
               Left            =   9000
               TabIndex        =   51
               Top             =   480
               Width           =   735
            End
         End
         Begin VB.TextBox txtInscricaoSuframaCliente 
            Height          =   315
            Left            =   9600
            TabIndex        =   40
            Top             =   1560
            Width           =   3975
         End
         Begin VB.TextBox txtInscricaoEstadualCliente 
            Height          =   315
            Left            =   600
            TabIndex        =   39
            Top             =   1560
            Width           =   3975
         End
         Begin VB.TextBox txtRazaoSocialCliente 
            Height          =   315
            Left            =   5400
            TabIndex        =   38
            Top             =   720
            Width           =   8175
         End
         Begin VB.TextBox txtCNPJCliente 
            Height          =   315
            Left            =   600
            TabIndex        =   37
            Top             =   720
            Width           =   3975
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
            Index           =   0
            Left            =   4560
            TabIndex        =   36
            Top             =   720
            Width           =   375
         End
         Begin VB.CheckBox ChkClienteIsento 
            Caption         =   "Isento"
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
            Height          =   255
            Left            =   5400
            TabIndex        =   35
            Top             =   1560
            Width           =   1575
         End
         Begin VB.TextBox txtEmailCliente 
            Height          =   315
            Left            =   600
            TabIndex        =   34
            Top             =   2400
            Width           =   9015
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Inscrição Suframa"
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
            Left            =   9600
            TabIndex        =   64
            Top             =   1320
            Width           =   1785
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Inscrição Estadual"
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
            Index           =   38
            Left            =   600
            TabIndex        =   63
            Top             =   1320
            Width           =   1815
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Razão Social"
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
            Index           =   40
            Left            =   5520
            TabIndex        =   62
            Top             =   480
            Width           =   1245
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "CNPJ"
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
            Index           =   41
            Left            =   600
            TabIndex        =   61
            Top             =   480
            Width           =   480
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "E-Mail"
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
            Index           =   39
            Left            =   600
            TabIndex        =   60
            Top             =   2160
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Height          =   6735
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   14055
         Begin VB.TextBox txtOrdemServico 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   12840
            MaxLength       =   12
            TabIndex        =   233
            Top             =   240
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtPedidoVenda 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   12840
            MaxLength       =   12
            TabIndex        =   188
            Top             =   960
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtHoraSaida 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   11160
            MaxLength       =   12
            TabIndex        =   177
            Top             =   3480
            Width           =   2655
         End
         Begin VB.TextBox txtHoraEmissao 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   3600
            MaxLength       =   12
            TabIndex        =   176
            Top             =   3480
            Width           =   1815
         End
         Begin VB.TextBox TxtContrato 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   10800
            MaxLength       =   10
            TabIndex        =   152
            Top             =   600
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.TextBox txtSubContrato 
            BackColor       =   &H00FFFFFF&
            DataField       =   "Cnpj"
            DataSource      =   "datCliente"
            Height          =   300
            Left            =   12240
            MaxLength       =   20
            TabIndex        =   151
            ToolTipText     =   "Versão do Contrato"
            Top             =   600
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtAutomatico 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   12840
            MaxLength       =   12
            TabIndex        =   150
            Top             =   600
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.TextBox txtSerie 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   2760
            MaxLength       =   1
            TabIndex        =   5
            Top             =   840
            Width           =   1455
         End
         Begin VB.TextBox TxtNumeroNFe 
            Alignment       =   2  'Center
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
            Height          =   315
            Left            =   960
            MaxLength       =   12
            TabIndex        =   3
            Top             =   840
            Width           =   1455
         End
         Begin SimpleCombo.Combo CboTipoOperacao 
            Height          =   315
            Left            =   960
            TabIndex        =   7
            Top             =   1680
            Width           =   6135
            _ExtentX        =   10821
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
         Begin SimpleCombo.Combo cboFinalidadeEmissao 
            Height          =   315
            Left            =   7680
            TabIndex        =   9
            Top             =   1680
            Width           =   6135
            _ExtentX        =   10821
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
         Begin SimpleCombo.Combo cboTipoEmissao 
            Height          =   315
            Left            =   4320
            TabIndex        =   11
            Top             =   2520
            Width           =   2775
            _ExtentX        =   4895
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
         Begin SimpleCombo.Combo CboImpressaoDanfe 
            Height          =   315
            Left            =   7680
            TabIndex        =   13
            Top             =   2520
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
         Begin SimpleCombo.Combo CboFormaPagamento 
            Height          =   315
            Left            =   11160
            TabIndex        =   15
            Top             =   2520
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
         Begin rdActiveDate.ActiveDate actDataEmissao 
            Height          =   315
            Left            =   960
            TabIndex        =   16
            Top             =   3480
            Width           =   1815
            _ExtentX        =   3201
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
         Begin rdActiveDate.ActiveDate ActDataSaida 
            Height          =   315
            Left            =   7680
            TabIndex        =   19
            Top             =   3480
            Width           =   2655
            _ExtentX        =   4683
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
         Begin SimpleCombo.Combo CboConsumidorFinal 
            Height          =   315
            Left            =   960
            TabIndex        =   23
            Top             =   4320
            Width           =   6135
            _ExtentX        =   10821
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
         Begin SimpleCombo.Combo CboTipoAtendimento 
            Height          =   315
            Left            =   7680
            TabIndex        =   25
            Top             =   4320
            Width           =   6135
            _ExtentX        =   10821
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
         Begin SimpleCombo.Combo CboNaturezaOperacao 
            Height          =   315
            Left            =   960
            TabIndex        =   175
            Top             =   5160
            Width           =   6135
            _ExtentX        =   10821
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
         Begin SimpleCombo.Combo cboTipoOperacaoDestino 
            Height          =   315
            Left            =   960
            TabIndex        =   182
            Top             =   2520
            Width           =   2775
            _ExtentX        =   4895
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
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Operação (Destino)"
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
            Left            =   960
            TabIndex        =   183
            Top             =   2280
            Width           =   2745
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Natureza de Operação"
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
            Left            =   960
            TabIndex        =   26
            Top             =   4920
            Width           =   2220
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Atendimento"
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
            Left            =   7680
            TabIndex        =   24
            Top             =   4080
            Width           =   2055
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Consumidor Final"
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
            Left            =   960
            TabIndex        =   22
            Top             =   4080
            Width           =   1650
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Hora de Saida/Entrada"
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
            Left            =   11160
            TabIndex        =   21
            Top             =   3240
            Width           =   2235
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Data de Saida/Entrada"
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
            Left            =   7680
            TabIndex        =   20
            Top             =   3240
            Width           =   2250
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Hora de Emissão"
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
            Left            =   3600
            TabIndex        =   18
            Top             =   3240
            Width           =   1620
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Data de Emissão"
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
            Left            =   960
            TabIndex        =   17
            Top             =   3240
            Width           =   1635
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Forma de Pagamento"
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
            Left            =   11160
            TabIndex        =   14
            Top             =   2280
            Width           =   2085
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Impressão da Danfe"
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
            Left            =   7680
            TabIndex        =   12
            Top             =   2280
            Width           =   1965
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Emissão"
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
            Left            =   4320
            TabIndex        =   10
            Top             =   2280
            Width           =   1590
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Finalidade de Emissão"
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
            Left            =   7680
            TabIndex        =   8
            Top             =   1440
            Width           =   2145
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo de Operação"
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
            Left            =   960
            TabIndex        =   6
            Top             =   1440
            Width           =   1755
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Serie"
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
            Left            =   2760
            TabIndex        =   4
            Top             =   600
            Width           =   495
         End
         Begin VB.Label LabelEstoque 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H8000000B&
            BackStyle       =   0  'Transparent
            Caption         =   "Numero Nfe"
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
            Index           =   32
            Left            =   960
            TabIndex        =   2
            Top             =   600
            Width           =   1140
         End
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   14160
         Y1              =   1920
         Y2              =   1920
      End
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   0
      Left            =   12720
      TabIndex        =   29
      ToolTipText     =   "Sair da Emissão de Notas"
      Top             =   7320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1085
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
      Picture         =   "Faturamento_Nfe.frx":18F8
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   2
      Left            =   9600
      TabIndex        =   30
      ToolTipText     =   "Pesquisa Nota"
      Top             =   7320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1085
      Caption         =   "Consultar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Faturamento_Nfe.frx":1AEC
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   3
      Left            =   8040
      TabIndex        =   31
      ToolTipText     =   "Confirma Nota"
      Top             =   7320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1085
      Caption         =   "Confirmar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Faturamento_Nfe.frx":1CF7
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   5
      Left            =   120
      TabIndex        =   32
      ToolTipText     =   "Reprocessar Nota"
      Top             =   7320
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   1085
      Caption         =   "Reprocessar Nfe"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Faturamento_Nfe.frx":1EEA
      BackColor       =   14215660
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   4
      Left            =   6360
      TabIndex        =   148
      ToolTipText     =   "Emitir nova nota"
      Top             =   7320
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1085
      Caption         =   "Nova Nota"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Faturamento_Nfe.frx":20E5
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
      Height          =   615
      Index           =   1
      Left            =   11160
      TabIndex        =   28
      ToolTipText     =   "Exclusão da Nota"
      Top             =   7320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1085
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
      Picture         =   "Faturamento_Nfe.frx":22CA
      BackColor       =   14215660
      ForeColor       =   0
   End
   Begin VB.Label LabelEstoque 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H8000000B&
      BackStyle       =   0  'Transparent
      Caption         =   "Inscrição Estadual"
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
      Index           =   18
      Left            =   720
      TabIndex        =   27
      Top             =   3720
      Width           =   1815
   End
End
Attribute VB_Name = "FaturamentoNfe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rstNotas As New ADODB.Recordset
Dim rstNotasItens As New ADODB.Recordset
Dim rstViewPedidos As New ADODB.Recordset
Dim rstEmpresa As New ADODB.Recordset
Dim rstConfigurarAmbiente As New ADODB.Recordset
Dim cmdConfigurarAmbiente As New ADODB.Command
Dim cmdEmpresa As New ADODB.Command
Dim Cmd As New ADODB.Command
Dim SqlViewNotas As String
Dim SqlViewNotasItens As String
Dim ExtensoOne As String
Dim ExtensoTwo As String
Dim lSave As Boolean
Dim FlagEstoque As Boolean
Dim lparcelas As Integer
Dim CountLine As Integer
Dim TotalPedido As Double
Dim TotalIPI As Double
Dim VendaDePecas As Boolean
Dim IDPedido As Long
Dim axCFOP As String
Dim axCreditoICMS As Double
Dim TextoCredito As String
Dim IDNota As Long
Dim IDCliente As Long
Dim IDObra As Long
Dim vrtIDOrcamento As Long
Dim CaminhoNFe As String
Dim CaminhoNFeRetorno As String
Dim FlagStatus As Boolean
Dim FlagCancelada As Boolean
Dim Resultado As String
Dim Number As Long
Dim ProtocoloCancelada As String
Dim RespostaCancelada As String
Dim ChaveNFeCancelada As String
Dim ChaveEventoCancelada As String
Dim DataEventoCancelada As String
Dim HorarioDeVerao As Boolean
Dim Ambiente As String
Dim UltimaNotaEmitida As String
Dim DadosAdicionaisNota As String

Private Sub SCalculaTotalProduto()
        On Error Resume Next
        txtValorTotalProduto.Text = Format(CDbl(txtQuantidadeProduto.Text) * CDbl(txtValorUnitarioProduto) - CDbl(txtValorDescontoProduto), cMaskCurrency)
End Sub
Private Sub SLimparDadosClientes()
            txtRazaoSocialCliente.Text = vbNullString
            txtInscricaoEstadualCliente.Text = vbNullString
            txtInscricaoSuframaCliente.Text = vbNullString
            txtEmailCliente.Text = vbNullString
            txtLogradouroCliente.Text = vbNullString
            txtNumeroCliente.Text = vbNullString
            txtComplementoCliente.Text = vbNullString
            txtBairroCliente.Text = vbNullString
            txtBairroCliente.Text = vbNullString
            MaskCepCliente.Text = vbNullString
            txtTelefoneCliente.Text = vbNullString
            txtCidadeCliente.Text = vbNullString
            txtEstadoCliente.Text = vbNullString
            txtPaisCliente.Text = vbNullString
End Sub

Private Sub SDadosClientes(CNPJ As Boolean)
         Dim rstCliente As New ADODB.Recordset
         Dim cmdCliente As New ADODB.Command
         Dim axCep As String
         
         Set cmdCliente.ActiveConnection = CnnConexao
             cmdCliente.CommandText = IIf(CNPJ, "SP_ReturnCadastroClientesPorCNPJ", "SP_ReturnCadastroClientesPorID")
         Set rstCliente = cmdCliente.Execute(, IIf(CNPJ, txtCnpjCliente.Text, IDCliente), adCmdStoredProc)
         With rstCliente
                If .RecordCount > 0 Then
                    IDCliente = !ID_Cliente
                    txtCnpjCliente.Text = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                    txtRazaoSocialCliente.Text = IIf(IsNull(!Nome), vbNullString, !Nome)
                    If Len(txtCnpjCliente.Text) > 14 Then
                       txtInscricaoEstadualCliente.Text = IIf(IsNull(!InscricaoEstadual), vbNullString, !InscricaoEstadual)
                    Else
                       ChkClienteIsento.Value = 1
                    End If
                    txtInscricaoSuframaCliente.Text = vbNullString
                    txtEmailCliente.Text = IIf(IsNull(!email), vbNullString, !email)
                    txtLogradouroCliente.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtNumeroCliente.Text = IIf(IsNull(!numero), vbNullString, !numero)
                    txtComplementoCliente.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    If Not IsNull(!cep) Then
                       axCep = F_OnlyNumbers(!cep)
                       axCep = Left(axCep, 5) & "-" & Right(axCep, 3)
                    End If
                    MaskCepCliente.Text = IIf(IsNull(axCep), vbNullString, axCep)
                    txtTelefoneCliente.Text = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                    txtCidadeCliente.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstadoCliente.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtPaisCliente.Text = "BRASIL"
                Else
                      S_ErroBox "Cliente não cadastrado...", _
                                "Informe um cliente cadastrado..", _
                                "Validação de Campos."
                End If
         End With
End Sub
Private Sub SLimparDadosProdutos()
        txtLinha.Text = vbNullString
        TxtProduto.Text = vbNullString
        txtDescricaoProduto.Text = vbNullString
        CboCFOP.id = 0
        txtUnidadeComercial.Text = vbNullString
        txtNCM.Text = vbNullString
        txtValorDescontoProduto.Text = 0
        txtQuantidadeProduto.Text = vbNullString
        txtValorUnitarioProduto.Text = vbNullString
        txtValorDescontoProduto.Text = vbNullString
        txtValorTotalProduto.Text = vbNullString
       
End Sub
Private Sub SDadosProdutos()
         Dim rstProduto As New ADODB.Recordset
         Dim cmdProduto As New ADODB.Command
         
         Set cmdProduto.ActiveConnection = CnnConexao
             cmdProduto.CommandText = IIf(CboPesquisar.id = 1, "SP_ReturnDadosProduto", "SP_ReturnDadosAcessorios")
         Set rstProduto = cmdProduto.Execute(, TxtProduto.Text, adCmdStoredProc)
         With rstProduto
                If .RecordCount > 0 Then
                    txtDescricaoProduto.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                    txtUnidadeComercial.Text = IIf(IsNull(!Sigla), "PC", !Sigla)
                    txtNCM.Text = IIf(IsNull(!NCM), vbNullString, !NCM)
                    txtValorUnitarioProduto = IIf(IsNull(!ValorVenda), 0, Format(!ValorVenda, cMaskCurrency))
                    txtValorDescontoProduto.Text = 0
                    If CboTipoOperacao.Text = "1 - Saida" Then
                       CboCFOP.id = 341
                    Else
                       CboCFOP.id = 69
                    End If
                Else
                    S_ErroBox "Equipamento não foi encontrado.", _
                              "Informe um codigo de Equipamento valido.", _
                              "Validação de dados."
                    TxtProduto.Text = vbNullString
                    TxtProduto.SetFocus
                End If
         End With
End Sub
Private Sub STitleProdutos()
        With MSHFlexGridProdutos
             .Clear: .Rows = 2: .Cols = 10: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .Text = "Código": .ColWidth(1) = 1500: .ColAlignment(1) = flexAlignLeftCenter
             .Col = 2: .Text = "Descrição": .ColWidth(2) = 5200: .ColAlignment(2) = flexAlignLeftCenter
             .Col = 3: .Text = "Unid.": .ColWidth(3) = 800: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "CFOP": .ColWidth(4) = 800: .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .Text = "NCM": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignLeftCenter
             .Col = 6: .Text = "Qtde": .ColWidth(6) = 800: .ColAlignment(6) = flexAlignRightCenter
             .Col = 7: .Text = "Unitário": .ColWidth(7) = 1200: .ColAlignment(7) = flexAlignRightCenter
             .Col = 8: .Text = "Desconto": .ColWidth(8) = 1200: .ColAlignment(8) = flexAlignRightCenter
             .Col = 9: .Text = "Total": .ColWidth(9) = 1200: .ColAlignment(9) = flexAlignRightCenter
             .Row = 1: .Col = 2
         End With
End Sub
'Private Sub STitleDuplicatas()
'        With MSHFlexGridDuplicatas
'             .Clear: .Rows = 2: .Cols = 4: .Row = 0
'             .Col = 0: .ColWidth(0) = 0
'             .Col = 1: .Text = "Numero Duplicata": .ColWidth(1) = 3220: .ColAlignment(1) = flexAlignLeftCenter
'             .Col = 2: .Text = "Vencimento": .ColWidth(2) = 3250: .ColAlignment(2) = flexAlignLeftCenter
'             .Col = 3: .Text = "Valor.": .ColWidth(3) = 3500: .ColAlignment(3) = flexAlignLeftCenter
'             .Row = 1: .Col = 2
'         End With
'End Sub

Private Sub SIncluirProduto()
        If Not FNotas("NCM") Then GoTo GoSToSaveProduto
        If Not FNotas("Produto") Then GoTo GoSToSaveProduto
        If Not FNotas("CFOP") Then GoTo GoSToSaveProduto
        If Not FNotas("Unidade") Then GoTo GoSToSaveProduto
        If Not FNotas("Quantidade") Then GoTo GoSToSaveProduto
        If Not FNotas("ValorUnitario") Then GoTo GoSToSaveProduto
        If Not FNotas("Desconto") Then GoTo GoSToSaveProduto
        If Not FNotas("ValorTotal") Then GoTo GoSToSaveProduto

        'If txtLinha.Text <> vbNullString Then
        '      MSHFlexGridProdutos.RemoveItem txtLinha.Text
        'End If
              
         With MSHFlexGridProdutos
                 If txtLinha.Text <> vbNullString Then
                        .TextMatrix(txtLinha.Text, 0) = 0
                        .TextMatrix(txtLinha.Text, 1) = IIf(IsNull(TxtProduto.Text), vbNullString, TxtProduto.Text)
                        .TextMatrix(txtLinha.Text, 2) = IIf(IsNull(txtDescricaoProduto.Text), vbNullString, txtDescricaoProduto.Text)
                        .TextMatrix(txtLinha.Text, 3) = IIf(IsNull(txtUnidadeComercial.Text), vbNullString, txtUnidadeComercial.Text)
                        .TextMatrix(txtLinha.Text, 4) = IIf(IsNull(CboCFOP.Text), vbNullString, CboCFOP.Text)
                        .TextMatrix(txtLinha.Text, 5) = IIf(IsNull(txtNCM.Text), vbNullString, txtNCM.Text)
                        .TextMatrix(txtLinha.Text, 6) = IIf(IsNull(txtQuantidadeProduto.Text), 0, txtQuantidadeProduto.Text)
                        .TextMatrix(txtLinha.Text, 7) = Format(IIf(IsNull(txtValorUnitarioProduto.Text), 0, txtValorUnitarioProduto.Text), cMaskCurrency)
                        .TextMatrix(txtLinha.Text, 8) = Format(IIf(IsNull(txtValorDescontoProduto.Text), 0, txtValorDescontoProduto.Text), cMaskCurrency)
                        .TextMatrix(txtLinha.Text, 9) = Format(IIf(IsNull(txtValorTotalProduto.Text), 0, txtValorTotalProduto.Text), cMaskCurrency)
                 
                 
                 Else
         
                        .TextMatrix(.Rows - 1, 0) = 0
                        .TextMatrix(.Rows - 1, 1) = IIf(IsNull(TxtProduto.Text), vbNullString, TxtProduto.Text)
                        .TextMatrix(.Rows - 1, 2) = IIf(IsNull(txtDescricaoProduto.Text), vbNullString, txtDescricaoProduto.Text)
                        .TextMatrix(.Rows - 1, 3) = IIf(IsNull(txtUnidadeComercial.Text), vbNullString, txtUnidadeComercial.Text)
                        .TextMatrix(.Rows - 1, 4) = IIf(IsNull(CboCFOP.Text), vbNullString, CboCFOP.Text)
                        .TextMatrix(.Rows - 1, 5) = IIf(IsNull(txtNCM.Text), vbNullString, txtNCM.Text)
                        .TextMatrix(.Rows - 1, 6) = IIf(IsNull(txtQuantidadeProduto.Text), 0, txtQuantidadeProduto.Text)
                        .TextMatrix(.Rows - 1, 7) = Format(IIf(IsNull(txtValorUnitarioProduto.Text), 0, txtValorUnitarioProduto.Text), cMaskCurrency)
                        .TextMatrix(.Rows - 1, 8) = Format(IIf(IsNull(txtValorDescontoProduto.Text), 0, txtValorDescontoProduto.Text), cMaskCurrency)
                        .TextMatrix(.Rows - 1, 9) = Format(IIf(IsNull(txtValorTotalProduto.Text), 0, txtValorTotalProduto.Text), cMaskCurrency)
                         .AddItem vbNullString
                End If
               
                If .Rows = 2 Then .AddItem vbNullString
         End With
         
         SCalculoNota
         SLimparDadosProdutos
         
GoSToSaveProduto:
         S_EndOFMessage
End Sub
Private Sub SRemoverProduto()
        If txtLinha.Text = vbNullString Then
            S_ErroBox "Para Excluir um Equipamento, clique na grid para carregar o Equipamento.", _
                      "Depois Clique em Remover.", _
                      "Validação de dados."
            Exit Sub
        End If
        
        If MsgBox("Deseja realmente Excluir este Equipamento?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Exclusão do Equipamento...") = vbNo Then GoTo GoSToCancelarNFeProduto
                  
        If txtLinha.Text <> vbNullString Then MSHFlexGridProdutos.RemoveItem txtLinha.Text
        SCalculoNota
        SLimparDadosProdutos
        
GoSToCancelarNFeProduto:

End Sub

Private Sub SCalculoNota()
          Dim pContadorLoop As Currency

          txtTotalNota.Text = "0,00"
          txtTotalDesconto.Text = "0,00"
          With MSHFlexGridProdutos
                For pContadorLoop = 1 To .Rows - 1
                     If .TextMatrix(pContadorLoop, 9) <> "" Then txtTotalNota.Text = CDbl(txtTotalNota.Text) + CDbl(.TextMatrix(pContadorLoop, 9))
                     If .TextMatrix(pContadorLoop, 8) <> "" Then txtTotalDesconto.Text = CDbl(txtTotalDesconto.Text) + CDbl(.TextMatrix(pContadorLoop, 8))
                Next
          End With
          txtTotalDesconto.Text = Format(txtTotalDesconto.Text, cMaskCurrency)
          txtTotalProdutos.Text = Format(txtTotalNota.Text, cMaskCurrency)
          txtTotalNota.Text = txtTotalNota.Text + CDbl(txtTotalOutrasDespesas.Text) - txtTotalDesconto.Text
          txtTotalNota.Text = Format(txtTotalNota.Text, cMaskCurrency)
          
          S_EndOFMessage
End Sub

Private Function FNotas(argFields As String)
        Dim Flag As Boolean
        Let Flag = True
        Dim SimplesRemessa As Boolean

        Select Case argFields
               Case "Conexão"
                    If CnnConexao.State = 0 Then ' 0 = desconectad
                         S_ErroBox "Conexão com o Servidor não disponivel.", _
                                   "Verifique a conexão de rede.", _
                                   "Validação de dados."
                         Flag = False
                    End If
               Case "Cancelada"
                    If FlagCancelada Then
                         S_ErroBox "Nota Fiscal cancelada.", _
                                   "Não pode ser alterada.", _
                                   "Validação de dados."
                         Flag = False
                    End If
               Case "TipoOperacao"
                     If CboTipoOperacao.id = 0 Then
                        S_ErroBox "Tipo Operação não pode ficar em branco.", _
                                  "Informe o Tipo de Operação.", _
                                  "Validação de dados."
                         Flag = False
                    End If
               Case "TipoOperacaoDestino"
                    If cboTipoOperacaoDestino.id = 0 Then
                        S_ErroBox "Tipo Operação (Destino) não pode ficar em branco.", _
                                  "Informe o Tipo de Operação (Destino).", _
                                  "Validação de dados."
                         Flag = False
                    End If
               
               Case "Status"
                    If FlagStatus Then
                        S_ErroBox "Nota Fiscal já autorizada.", _
                                  "Não pode ser alterada.", _
                                  "Validação de dados."
                         Flag = False
                    End If
               Case "CaminhoNFe"
                    If Dir$(CaminhoNFe) = "" Then
                        S_ErroBox " A pasta para gerar o arquivo de transmissão não foi encontrada nesta maquina.", _
                                  "Entrar em contato com o Suporte Tecnico.", _
                                  "Validação de dados."
                       Flag = False
                    End If
               Case "Data"
                    If actDataEmissao.Text = vbNullString Then
                       S_ErroBox "Não foi informado a data de emissão da Nota.", _
                                 "É necessário informar a data de emissão.", _
                                 "Validação de dados."
                       Flag = False
                    End If
               Case "DataVencimento"
                    SimplesRemessa = InStr(1, CboNaturezaOperacao.Text, "REMESSA")

'                   S_ErroBox "Não foi informado a data de Vencimento da Nota.", _
'                             "É necessário informar pelo menos uma data de Vencimento.", _
'                             "Validação de dados."
'                       Flag = False
     
               Case "Cliente"
                    If IDCliente = 0 Then
                       S_ErroBox "Cliente não informado.", _
                                 "Verifique os dados do cliente.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
                    If txtCnpjCliente.Text = vbNullString Or txtRazaoSocialCliente.Text = vbNullString Or _
                       txtLogradouroCliente.Text = vbNullString Or txtNumeroCliente.Text = vbNullString Or txtBairroCliente.Text = vbNullString Or _
                       MaskCepCliente.Text = vbNullString Or txtCidadeCliente.Text = vbNullString Or txtEstadoCliente.Text = vbNullString Then
                            S_ErroBox "Há dados obrigatorios do Cliente que não foram informados.", _
                                      "Verifique os dados do cliente. Altere no cadastro de clientes.", _
                                      "Validação de dados."
                            Let Flag = False
                    End If
               Case "NaturezaOperacao"
                    If CboNaturezaOperacao.id = 0 Then
                       S_ErroBox "Natureza de Operação não informada.", _
                                 "Informe a Natureza de Operação.", _
                                 "Validação de dados."
                       Let Flag = False
                    End If
               Case "NCM"
                    If txtNCM.Text = vbNullString Then
                        S_ErroBox "NCM em Branco...", _
                                  "O campo NCM não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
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
                 Case "GradeProdutos"
                      Dim CountDetalhes As Integer
                      With MSHFlexGridProdutos
                           Flag = False
                           For CountDetalhes = 1 To .Rows - 1
                               If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                  Flag = True
                                  Exit For
                               End If
                           Next
                           For CountDetalhes = 1 To .Rows - 1
                               If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                  
                                  If Trim(.TextMatrix(CountDetalhes, 2)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 3)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 4)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 5)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 6)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 7)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 8)) = vbNullString Then Flag = False
                                  If Trim(.TextMatrix(CountDetalhes, 9)) = vbNullString Then Flag = False
                               End If
                           Next
                           If Not Flag Then
                                S_ErroBox "Há informações em branco na grade de produtos...", _
                                          "Insira informação valida...", _
                                          "Validação de Campos."
                         End If
                     End With
                     Case "NotaReferenciada"
                         If InStr(CboNaturezaOperacao.Text, "Devolução") = 1 And IsNull(txtNotaReferenciada.Text) Then
                               S_ErroBox "Nota de Devolução. Informe a NF-e Referenciada...", _
                                         "Informe a Nota Referenciada na Aba Informações Adicionais.", _
                                         "Validação de Campos."
                         End If
                         If InStr(CboNaturezaOperacao.Text, "Devolução") = 1 And cboFinalidadeEmissao.Text <> "4 - Devolução/Retorno" Then
                            S_ErroBox "Nota de Devolução. Informe a Finalidade de Emissão com o tipo 4 - Devolução/Retorno.", _
                                         "Informe a Finalidade de Emissão - Devolução/Retorno.", _
                                         "Validação de Campos."
                         End If
                     Case "Duplicatas"
                          If InStr(CboNaturezaOperacao.Text, "Devolução") = 0 And txtNumeroFatura.Text = "" Or txtValorOriginalFatura.Text = "" Or txtValorDescontoFatura.Text = "" Or txtValorLiquidoFatura.Text = "" And txtParcelaDuplicata1.Text <> "" Then
                                S_ErroBox "Foi informado as Duplicatas na Nota e não foi informado aos dados da Fatura.", _
                                          "Preencha os campos da Fatura.", _
                                          "Validação de Campos."
                          
                          End If
                          
        End Select

        If Not Flag Then
            Select Case argFields
                   Case "Conexão": SSTabNotasFiscais.Tab = 0
                   Case "Cancelada": SSTabNotasFiscais.Tab = 0
                   Case "TipoOperacao": SSTabNotasFiscais.Tab = 0: CboTipoOperacao.SetFocus
                   Case "TipoOperacaoDestino": SSTabNotasFiscais.Tab = 0: cboTipoOperacaoDestino.SetFocus
                   Case "Data": SSTabNotasFiscais.Tab = 0: actDataEmissao.SetFocus
                   Case "Cliente": SSTabNotasFiscais.Tab = 1: txtCnpjCliente.SetFocus
                   Case "NaturezaOperacao": SSTabNotasFiscais.Tab = 0: CboNaturezaOperacao.SetFocus
                   Case "Status": SSTabNotasFiscais.Tab = 7
                   Case "GradeProdutos": SSTabNotasFiscais.Tab = 2
                   Case "Duplicatas": SSTabNotasFiscais.Tab = 5: txtNumeroFatura.SetFocus
                   Case "NotaReferenciada": SSTabNotasFiscais.Tab = 6: txtNotaReferenciada.SetFocus
                  ' Case "DataVencimento": SSTabNotasFiscais.Tab = 1: ActDataVencimento1.SetFocus
            End Select
        End If

        FNotas = Flag
End Function
Private Sub SCombos()
          
            
        S_Message "Carregando Combos..."
            Dim rstCombos As New ADODB.Recordset
            Dim cmdCombos As New ADODB.Command
    
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_TipoOperacao"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboTipoOperacao.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_TipoOperacaoDestino"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboTipoOperacaoDestino.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_FinalidadeEmissao"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboFinalidadeEmissao.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
       
           Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_ConsumidorFinal"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboConsumidorFinal.DataArray = .GetRows(.RecordCount)
                    CboConsumidorFinal.id = 2
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
       
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_TipoEmissao"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboTipoEmissao.DataArray = .GetRows(.RecordCount)
                    cboTipoEmissao.id = 1
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_FormaPagamento"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboFormaPagamento.DataArray = .GetRows(.RecordCount)
                    cboFormaPagamento.id = 3
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_TipoImpressao"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboImpressaoDanfe.DataArray = .GetRows(.RecordCount)
                    CboImpressaoDanfe.id = 1
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_ConsumidorFinal"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboConsumidorFinal.DataArray = .GetRows(.RecordCount)
                    CboConsumidorFinal.id = 2
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_TipoAtendimento"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboTipoAtendimento.DataArray = .GetRows(.RecordCount)
                    CboTipoAtendimento.id = 1
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
           Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_ModalidadeFrete"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboModalidadeFrete.DataArray = .GetRows(.RecordCount)
                    cboModalidadeFrete.id = 4
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_CFOP"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboCFOP.DataArray = .GetRows(.RecordCount)
                    CboCFOP.id = 400
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
            
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_Transportadoras"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    cboTransportadora.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
       
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_CFOPDescricao"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboNaturezaOperacao.DataArray = .GetRows(.RecordCount)
                    CboNaturezaOperacao.id = 400
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
        
            Set cmdCombos.ActiveConnection = CnnConexao
                cmdCombos.CommandText = "Pesquisa_Pesquisar"
            Set rstCombos = cmdCombos.Execute(, , adCmdStoredProc)
            With rstCombos
                 If .RecordCount > 0 Then
                    .MoveFirst
                    CboPesquisar.DataArray = .GetRows(.RecordCount)
                 End If
                 .Close
            End With
            Set cmdCombos = Nothing
            Set rstCombos = Nothing
        
        S_EndOFMessage

End Sub


Private Sub SPedidosNotas(Arg As String, Consulta As Boolean)
         Dim rstViewPedidos As New ADODB.Recordset
         Dim Cmd As New ADODB.Command
         Dim NewArgID As Integer
       
         If Arg = vbNullString Then
            S_ErroBox "O numero do Pedido não foi digitado.", "Digite o numero do pedido", "Pesquisa de Pedidos"
            Exit Sub
         End If
         
         S_Message "Consultando Pedidos..."
         Set Cmd.ActiveConnection = CnnConexao
         Cmd.CommandText = "[SP_Return_PedidosVendas]"
         Set rstViewPedidos = Cmd.Execute(, Array(Arg), adCmdStoredProc)
         With rstViewPedidos
              If .RecordCount = 0 Then
                 S_ErroBox "Pedido não encontrado.", "Digite outro pedido", "Pesquisa de Pedidos"
                 GoTo GoF_ConsultaPedidos
              End If
              'If Not Consulta And !NotaFiscal <> 0 Then
              '   S_ErroBox "Este Pedido já foi Faturado.", "Digite outro pedido", "Pesquisa de Pedidos"
              '   GoTo GoF_ConsultaPedidos
              'End If
              .MoveLast: .MoveFirst
              
              txtRazaoSocialCliente.Text = IIf(IsNull(!Nome), vbNullString, !Nome)
              IDCliente = !ID_Cliente
              IDPedido = !ID_PedidoVendas
              TotalPedido = Format(CDbl(IIf(Trim(!ValorTotal) = vbNullString, "0", !ValorTotal)), cMaskCurrency)
              txtTotalNota.Text = Format(CDbl(IIf(Trim(!ValorTotal) = vbNullString, "0", !ValorTotal)), cMaskCurrency)
              txtTotalIcms = 0
              txtBaseCalculoIcms.Text = 0
                        
         End With
         If Trim(txtRazaoSocialCliente.Text) = vbNullString Then
            SSTabNotasFiscais.Tab = 1
            txtCnpjCliente.SetFocus
         Else
           SSTabNotasFiscais.Tab = 0
           CboNaturezaOperacao.SetFocus
         End If
GoF_ConsultaPedidos:
                S_EndOFMessage
End Sub

Private Sub SAlterarCFOPProdutos()
        Dim CountDetalhes As Integer
        With MSHFlexGridProdutos
                For CountDetalhes = 1 To .Rows - 1
                    If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                         .TextMatrix(CountDetalhes, 4) = CboNaturezaOperacao.Column(2)
                    End If
                Next
       End With
End Sub

Private Sub SAlterarCFOPProdutosNotaRetorno()
        If CboNaturezaOperacao.id = 69 Then
             Dim CountDetalhes As Integer
             With MSHFlexGridProdutos
                     For CountDetalhes = 1 To .Rows - 1
                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                              .TextMatrix(CountDetalhes, 4) = "1554"
                         End If
                     Next
             End With
       End If
End Sub
Private Sub SToLastRegister()
        F_NavigateRegister rstNotas, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstNotas, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstNotas, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstNotas, MOVE_FIRST, Me
        SToLoad
End Sub
       
Private Sub SToSearch()
          With ToolsSensitiveSearchNFe
                .PassVarWhoForm = Me.Name
                .PassVarWhoField = "NFe"
                .Show
          End With
          S_EndOFMessage
End Sub

Private Sub SToCancelarNFe()
        On Error GoTo ErrorCancelarNFe

        If Trim(TxtNumeroNFe.Text) = vbNullString Then
           S_ErroBox "Não há numero da NFe...", _
                     "Para poder cancelar é necessário que o numero da Nota Fiscal esteja ativo em tela.", _
                     "Cancelamento não pode ser efetuado..."
           GoTo GoSToCancelarNFe
        End If
        If LblChave.Caption = vbNullString Then
                S_ErroBox "Nota Fiscal não autorizada, não pode ser cancelada.", _
                          "Só é possivel cancelar uma Nota autorizada.", _
                          "Validação de dados."
                Exit Sub
        End If
        If FlagCancelada Then
                S_ErroBox "Nota Fiscal já cancelada. .", _
                          "Verifique a Nota Fiscal que deseja cancelar.", _
                          "Validação de dados."
                Exit Sub
        End If
        If Format(actDataEmissao.Text, "yyyymmdd") - Format(Date, "yyyymmdd") > 1 Then
               S_ErroBox "Nota Fiscal emitida a mais de 24 horas, não pode ser cancelada.", _
                          "Só é possivel cancelar uma nota emitida a menos de 24 horas.", _
                          "Validação de dados."
                Exit Sub
        End If

        
        If MsgBox("Deseja realmente Cancelar esta Nota Fiscal ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToCancelarNFe

        ProtocoloCancelada = vbNullString
        RespostaCancelada = vbNullString
        ChaveNFeCancelada = vbNullString
        ChaveEventoCancelada = vbNullString
        DataEventoCancelada = vbNullString
       
        Number = FreeFile
        Resultado = Dir$(CaminhoNFe & "NF" & TxtNumeroNFe.Text & ".txt")
        If Resultado <> "" Then Kill CaminhoNFe & "*.txt"
        Open CaminhoNFe & "NF" & TxtNumeroNFe.Text & ".txt" For Append As #Number
        
'        Print #Number, "EVENTO|1|"       '
'        Print #Number, "A|1.00|CANCELAMENTO|"
'        Print #Number, "B|35|1|" & F_OnlyNumbers(LblChave.Caption) & "|" & Format(Date, "yyyy-mm-dd") & "|" & Format(time, "Long Time") & "|-03:00|110111|1|"
'        Print #Number, "C02|" & F_OnlyNumbers(rstEmpresa!CNPJ) & "|"
'        Print #Number, "E|Cancelamento|" & LblProtocolo.Caption & "|Erro de Digitacao|"
'       'Print #Number, ""
'       'Print #Number, "RP|143160000511781|135|Evento registrado e vinculado a NF-e - Cancelamento|43160407364617000135550000000095151000095155|1101114316040736461700013555000000009515100009515501|2016-04-12T17:52:18-03:00|"
'        Close #Number
'
'        LblProtocoloCancelamento.Visible = True
'        LabelProtocoloCancelamento.Visible = True
'        FRetornoNFe TxtNumeroNFe.Text, True
        Dim NotaCancelada As String
        NotaCancelada = cancelarNFe(LblChave.Caption, Ambiente, Format(Date, "YYYY-MM-DD") & "T" & Format(time, "Long Time") & "-03:00", LblProtocolo.Caption, "ERRO DE DIGITACAO", "XP", CaminhoNFe, True)
       
        If StatuscancelarNFe = "200" Then
            CnnConexao.Execute "Update Faturamento_NotasFiscais  " & _
                               "set FlagCancelada = " & FlagCancelada & _
                               ",   DataCancelada = '" & Date & "'" & _
                               ",   ProtocoloCancelada  = '" & ProtocoloCancelada & "'" & _
                               ",   RespostaCancelada  = '" & RespostaCancelada & "'" & _
                               ",   ChaveNFeCancelada  = '" & ChaveNFeCancelada & "'" & _
                               ",   ChaveEventoCancelada = '" & ChaveEventoCancelada & "'" & _
                               ",   DataEventoCancelada =  '" & DataEventoCancelada & "'" & _
                               ",   UsuarioCancelada = '" & NomeUsuario & "'" & _
                               "    Where ID_NotaFiscal =  " & IDNota

                MsgBox "Cancelamento da Nota feito com sucesso...", vbOKOnly, "Cancelamento de Nota Fiscal"
                               
        Else
              MsgBox "Nota NÃO Cancelada. Evento já Processado Anteriomente e Autorizado", vbOKOnly, "Cancelamento de Nota Fiscal"
            
        End If

       

GoSToCancelarNFe:
        S_EndOFMessage
        Exit Sub
ErrorCancelarNFe:
        S_ErroBox "Problemas no Cancelamento da Nota Fiscal.", _
                  "Entre em contato com o suporte técnico.", _
                  "Validação de dados."
End Sub

Private Sub SLastLine(aGrade As MSHFlexGrid)
        Let CountLine = 0
        aGrade.SetFocus
End Sub
Private Sub SValorDuplicata(argValue As Currency)

        S_ToDivideInLine F_ValueExtensive(CDbl(argValue)), 80
        ExtensoOne = UCase(pExtensiveLineOne)
        ExtensoTwo = UCase(pExtensiveLineTwo)
        
End Sub

Private Sub SToLoad()
         On Error GoTo errSToLoad

         Dim rstItens As New ADODB.Recordset
         Dim i As Integer
         Dim rstConsulta As New ADODB.Recordset
         Dim CmdConsulta As New ADODB.Command
         
         SToNew

         If rstNotas.RecordCount = 0 Then GoTo GoSToLoad
         With rstNotas
              IDNota = !ID_NotaFiscal
              If Not IsNull(!Contrato) Then txtContrato.Text = !Contrato
              If Not IsNull(!NotaFiscal) Then TxtNumeroNFe.Text = !NotaFiscal
              If Not IsNull(!serie) Then txtSerie.Text = !serie
              If Not IsNull(!DataEmissao) Then actDataEmissao.Text = !DataEmissao
              If Not IsNull(!HoraEmissao) Then txtHoraEmissao.Text = !HoraEmissao
              If Not IsNull(!DataSaida) Then ActDataSaida.Text = !DataSaida
              If Not IsNull(!HoraSaida) Then txtHoraSaida.Text = !HoraSaida
              If Not IsNull(!ID_Cliente) Then IDCliente = !ID_Cliente
              If Not IsNull(!ID_TipoOperacao) Then CboTipoOperacao.id = !ID_TipoOperacao
              If Not IsNull(!ID_TipoOperacaoDestino) Then cboTipoOperacaoDestino.id = !ID_TipoOperacaoDestino
              If Not IsNull(!ID_FinalidadeEmissao) Then cboFinalidadeEmissao.id = !ID_FinalidadeEmissao
              If Not IsNull(!ID_TipoEmissao) Then cboTipoEmissao.id = !ID_TipoEmissao
              If Not IsNull(!ID_ImpressaoDanfe) Then CboImpressaoDanfe.id = !ID_ImpressaoDanfe
              If Not IsNull(!ID_FormaPagamento) Then cboFormaPagamento.id = !ID_FormaPagamento
              If Not IsNull(!ID_ConsumidorFinal) Then CboConsumidorFinal.id = !ID_ConsumidorFinal
              If Not IsNull(!ID_TipoAtendimento) Then CboTipoAtendimento.id = !ID_TipoAtendimento
              If Not IsNull(!ID_NaturezaOperacao) Then CboNaturezaOperacao.id = !ID_NaturezaOperacao
              If Not IsNull(!ID_Pedido) Then IDPedido = !ID_Pedido
              If Not IsNull(!ID_Transportadora) Then cboTransportadora.id = !ID_Transportadora
              If Not IsNull(!BaseCalculoIcms) Then txtBaseCalculoIcms.Text = Format(!BaseCalculoIcms, cMaskCurrency)
              If Not IsNull(!TotalIcms) Then txtTotalIcms.Text = Format(!TotalIcms, cMaskCurrency)
              If Not IsNull(!BaseCalculoST) Then txtBaseCalculoST.Text = Format(!BaseCalculoST, cMaskCurrency)
              If Not IsNull(!IcmsST) Then txtIcmsST.Text = Format(!IcmsST, cMaskCurrency)
              If Not IsNull(!TotalIS) Then txtTotalIS.Text = Format(!TotalIS, cMaskCurrency)
              If Not IsNull(!TotalIPI) Then txtTotalIPI.Text = Format(!TotalIPI, cMaskCurrency)
              If Not IsNull(!TotalPIS) Then txtTotalPIS.Text = Format(!TotalPIS, cMaskCurrency)
              If Not IsNull(!TotalCofins) Then txtTotalCofins.Text = Format(!TotalCofins, cMaskCurrency)
              If Not IsNull(!TotalFrete) Then txtTotalFrete.Text = Format(!TotalFrete, cMaskCurrency)
              If Not IsNull(!TotalSeguro) Then txtTotalSeguro.Text = Format(!TotalSeguro, cMaskCurrency)
              If Not IsNull(!TotalDesconto) Then txtTotalDesconto.Text = Format(!TotalDesconto, cMaskCurrency)
              If Not IsNull(!TotalOutrasDespesas) Then txtTotalOutrasDespesas.Text = Format(!TotalOutrasDespesas, cMaskCurrency)
              If Not IsNull(!TotalBaseISSQN) Then txtTotalBaseISSQN.Text = Format(!TotalBaseISSQN, cMaskCurrency)
              If Not IsNull(!TotalISSQN) Then txtTotalISSQN.Text = Format(!TotalISSQN, cMaskCurrency)
              If Not IsNull(!TotalProdutos) Then txtTotalProdutos.Text = Format(!TotalProdutos, cMaskCurrency)
              If Not IsNull(!TotalDaNota) Then txtTotalNota.Text = Format(!TotalDaNota, cMaskCurrency)
              If Not IsNull(!ID_ModalidadeFrete) Then cboModalidadeFrete.id = !ID_ModalidadeFrete
              If Not IsNull(!PlacaVeiculo) Then txtPlacaVeiculo.Text = !PlacaVeiculo
              If Not IsNull(!EstadoTransportadora) Then txtEstadoTransportadora.Text = !EstadoTransportadora
              If Not IsNull(!CodigoANTT) Then txtCodigoANTT.Text = !CodigoANTT
              If Not IsNull(!QuantidadeVolumes) Then txtQuantidadeVolumes.Text = !QuantidadeVolumes
              If Not IsNull(!Especie) Then txtEspecie.Text = !Especie
              If Not IsNull(!Marca) Then txtMarca.Text = !Marca
              If Not IsNull(!Numeracao) Then txtNumeracao.Text = !Numeracao
              If Not IsNull(!PesoLiquido) Then txtPesoLiquido.Text = !PesoLiquido
              If Not IsNull(!PesoBruto) Then txtPesoBruto.Text = !PesoBruto
              If Not IsNull(!NumeroFatura) Then txtNumeroFatura.Text = !NumeroFatura
              If Not IsNull(!ValorOriginalFatura) Then txtValorOriginalFatura.Text = Format(!ValorOriginalFatura, cMaskCurrency)
              If Not IsNull(!ValorDescontoFatura) Then txtValorDescontoFatura.Text = Format(!ValorDescontoFatura, cMaskCurrency)
              If Not IsNull(!ValorLiquidoFatura) Then txtValorLiquidoFatura.Text = Format(!ValorLiquidoFatura, cMaskCurrency)
              If Not IsNull(!ParcelaDuplicata1) Then txtParcelaDuplicata1.Text = !ParcelaDuplicata1
              If Not IsNull(!ParcelaDuplicata2) Then txtParcelaDuplicata2.Text = !ParcelaDuplicata2
              If Not IsNull(!ParcelaDuplicata3) Then txtParcelaDuplicata3.Text = !ParcelaDuplicata3
              If Not IsNull(!ParcelaDuplicata4) Then txtParcelaDuplicata4.Text = !ParcelaDuplicata4
              If Not IsNull(!ValorDuplicata1) Then txtValorDuplicata1.Text = Format(!ValorDuplicata1, cMaskCurrency)
              If Not IsNull(!ValorDuplicata2) Then txtValorDuplicata2.Text = Format(!ValorDuplicata2, cMaskCurrency)
              If Not IsNull(!ValorDuplicata3) Then txtValorDuplicata3.Text = Format(!ValorDuplicata3, cMaskCurrency)
              If Not IsNull(!ValorDuplicata4) Then txtValorDuplicata4.Text = Format(!ValorDuplicata4, cMaskCurrency)
              If Not IsNull(!VencimentoDuplicata1) Then ActVencimentoDuplicata1.Text = !VencimentoDuplicata1
              If Not IsNull(!VencimentoDuplicata2) Then ActVencimentoDuplicata2.Text = !VencimentoDuplicata2
              If Not IsNull(!VencimentoDuplicata3) Then ActVencimentoDuplicata3.Text = !VencimentoDuplicata3
              If Not IsNull(!VencimentoDuplicata4) Then ActVencimentoDuplicata4.Text = !VencimentoDuplicata4
              If Not IsNull(!InformacoesComplementaresContribuinte) Then txtInformacoesComplementaresContribuinte.Text = !InformacoesComplementaresContribuinte
              If Not IsNull(!InformacoesComplementaresFisco) Then txtInformacoesComplementaresFisco.Text = !InformacoesComplementaresFisco
              If Not IsNull(!NotaReferenciada) Then txtNotaReferenciada.Text = !NotaReferenciada
              If Not IsNull(!status) Then LblStatus.Caption = IIf(!FlagCancelada, "NOTA FISCAL CANCELADA", !status)
              If Not IsNull(!Protocolo) Then LblProtocolo.Caption = !Protocolo
              If Not IsNull(!Chave) Then LblChave.Caption = !Chave
              If Not IsNull(!FlagStatus) Then FlagStatus = !FlagStatus
              If Not IsNull(!FlagCancelada) Then FlagCancelada = !FlagCancelada
              
              
         End With
         SDadosClientes False
         
         'Carregar itens da Nota
         Set CmdConsulta.ActiveConnection = CnnConexao
             CmdConsulta.CommandText = "SP_ReturnNotasFiscaisItens"
         Set rstConsulta = CmdConsulta.Execute(, IDNota, adCmdStoredProc)
         STitleProdutos
         With rstConsulta
              If rstConsulta.RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_NotaFiscalitem
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = IIf(IsNull(!CFOP), vbNullString, !CFOP)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), 0, !quantidade)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = Format(IIf(IsNull(!Desconto), 0, !Desconto), cMaskCurrency)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            .MoveNext
                            MSHFlexGridProdutos.AddItem vbNullString
                   Loop
              End If
              .Close
              Set rstConsulta = Nothing
              Set CmdConsulta = Nothing
         End With
         

GoSToLoad:
         S_EndOFMessage

errSToLoad:
         Exit Sub
End Sub


Private Sub SToSave()
          On Error GoTo errGoSToSave

          Dim CountDetalhes As Integer
          Dim CountLine As Integer
          Dim axIDmovimentacao As Long
          Dim NewNumberNotaFiscal As Long
          
           S_Message "Consistindo dos dados para gravação..."
                If Not FNotas("Cancelada") Then GoTo GoSToSave
                If Not FNotas("Status") Then GoTo GoSToSave
                If Not FNotas("TipoOperacao") Then GoTo GoSToSave
                If Not FNotas("TipoOperacaoDestino") Then GoTo GoSToSave
                If Not FNotas("Data") Then GoTo GoSToSave
                If Not FNotas("Cliente") Then GoTo GoSToSave
                If Not FNotas("Pedido") Then GoTo GoSToSave
                If Not FNotas("DataVencimento") Then GoTo GoSToSave
                If Not FNotas("NaturezaOperacao") Then GoTo GoSToSave
                If Not FNotas("GradeProdutos") Then GoTo GoSToSave
                If Not FNotas("Conexão") Then GoTo GoSToSave
                If Not FNotas("NotaReferenciada") Then GoTo GoSToSave
                If Not FNotas("Duplicatas") Then GoTo GoSToSave
                
               'If Not FNotas("CaminhoNFe") Then GoTo GoSToSave
                If txtValorOriginalFatura.Text = vbNullString Then txtValorOriginalFatura.Text = 0
                If txtValorDescontoFatura.Text = vbNullString Then txtValorDescontoFatura.Text = 0
                If txtValorLiquidoFatura.Text = vbNullString Then txtValorLiquidoFatura.Text = 0
                If txtPesoLiquido.Text = vbNullString Then txtPesoLiquido.Text = 0
                If txtPesoBruto.Text = vbNullString Then txtPesoBruto.Text = 0
          
          If MsgBox("Confirma Emissão da Nota Fiscal?", _
                       vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                       "Pedido de Gravação...") = vbNo Then GoTo GoSToSave

         

          rstNotas.Close
          rstNotas.Open SqlViewNotas, CnnConexao, adOpenKeyset, adCmdTable
          
          
        'CnnConexao.BeginTrans
                    'Notas Fiscais
                    Dim axIniNFLastNumberNF As Long
                    Dim FlagEmitirNFe As Boolean
                    Dim Alteracao As Boolean
                    axCreditoICMS = F_ReadINI(App.Path & "\Inicializador.ini", "NF", "CreditoICMS")
                    FlagEmitirNFe = F_ReadINI(App.Path & "\Inicializador.ini", "NF", "EmitirNFe")
                    If TxtNumeroNFe.Text = vbNullString Then
                            Dim rstUltimaNota As New ADODB.Recordset
                            Dim rstVerificaNotaLancada As New ADODB.Recordset
                            Dim sqlUltimaNota As String
                            SConfigurarAmbiente
                            Let sqlUltimaNota = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                                "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
        
                           Set rstUltimaNota = CreateObject("ADODB.RecordSet")
                           Set rstUltimaNota.ActiveConnection = CnnConexao
                               rstUltimaNota.Open sqlUltimaNota, , adOpenKeyset, adCmdTable
                     
                           With rstUltimaNota
                                If .RecordCount > 0 Then
                                   .MoveLast: .MoveFirst
                                   HorarioDeVerao = !FlagAtivarHorarioVerao
                                   TxtNumeroNFe.Text = Val(!UltimaNota) + 1
                                   TxtNumeroNFe.Text = F_Zero(Str(TxtNumeroNFe.Text), 5)
                                   !UltimaNota = TxtNumeroNFe.Text
                                   .Update
                                   .Requery
                                   
                                End If
                            End With
                            rstUltimaNota.Close
                            
                            Let NewNumberNotaFiscal = F_Zero(TxtNumeroNFe.Text, 5)
                            
                            Let sqlUltimaNota = "Select NotaFiscal From Faturamento_NotasFiscais " & _
                                                "Where Faturamento_NotasFiscais.NotaFiscal = '" & TxtNumeroNFe.Text & "'"
                            
                            Set rstVerificaNotaLancada = CreateObject("ADODB.RecordSet")
                            Set rstVerificaNotaLancada.ActiveConnection = CnnConexao
                                rstVerificaNotaLancada.Open sqlUltimaNota, , adOpenKeyset, adCmdTable
                            
                            If Not rstVerificaNotaLancada.EOF Then
                                      S_ErroBox "A nota " & F_Zero(Str(NewNumberNotaFiscal), 5) & " já existe no banco de dados.", _
                                                "É necessário informar um numero de nota que não exista.", _
                                                "Validação de dados."
                                      TxtNumeroNFe.Text = vbNullString
                                      rstVerificaNotaLancada.Close
                                      Exit Sub
                            End If
                           Alteracao = False
                    Else
                           Let NewNumberNotaFiscal = TxtNumeroNFe.Text
                           Alteracao = True
                    End If
                    
          S_Message "Gravando Cabeça"
               With rstNotas
                      If IDNota = 0 Then
                          If Not Alteracao Then .AddNew
                      Else
                          .MoveLast: .MoveFirst
                          .Find "ID_NotaFiscal = " & IDNota
                      End If
                      !NotaFiscal = IIf(Trim(TxtNumeroNFe.Text) = vbNullString, Null, F_Zero(TxtNumeroNFe.Text, 5))
                      !serie = IIf(Trim(txtSerie.Text) = vbNullString, Null, txtSerie.Text)
                      !DataEmissao = IIf(Trim(actDataEmissao.Text) = vbNullString, Null, actDataEmissao.Text)
                      !HoraEmissao = IIf(Trim(txtHoraEmissao.Text) = vbNullString, Null, txtHoraEmissao.Text)
                      !DataSaida = IIf(Trim(ActDataSaida.Text) = vbNullString, Null, ActDataSaida.Text)
                      !HoraSaida = IIf(Trim(txtHoraSaida.Text) = vbNullString, Null, txtHoraSaida.Text)
                      !Contrato = IIf(Trim(txtContrato.Text) = vbNullString, Null, txtContrato.Text)
                      !ID_Cliente = IIf(Trim(IDCliente) = vbNullString, 0, IDCliente)
                      !ID_TipoOperacao = CboTipoOperacao.id
                      !ID_TipoOperacaoDestino = cboTipoOperacaoDestino.id
                      !ID_FinalidadeEmissao = cboFinalidadeEmissao.id
                      !ID_TipoEmissao = cboTipoEmissao.id
                      !ID_ImpressaoDanfe = CboImpressaoDanfe.id
                      !ID_FormaPagamento = cboFormaPagamento.id
                      !ID_ConsumidorFinal = CboConsumidorFinal.id
                      !ID_TipoAtendimento = CboTipoAtendimento.id
                      !ID_NaturezaOperacao = CboNaturezaOperacao.id
                      !ID_Pedido = IDPedido
                      !ID_Transportadora = cboTransportadora.id
                      !BaseCalculoIcms = CDbl(txtBaseCalculoIcms.Text)
                      !TotalIcms = CDbl(txtTotalIcms.Text)
                      !BaseCalculoST = CDbl(txtBaseCalculoST.Text)
                      !IcmsST = CDbl(txtIcmsST.Text)
                      !TotalIS = CDbl(txtTotalIS.Text)
                      !TotalIPI = CDbl(txtTotalIPI.Text)
                      !TotalPIS = CDbl(txtTotalPIS.Text)
                      !TotalCofins = CDbl(txtTotalCofins.Text)
                      !TotalFrete = CDbl(txtTotalFrete.Text)
                      !TotalSeguro = CDbl(txtTotalSeguro.Text)
                      !TotalDesconto = CDbl(txtTotalDesconto.Text)
                      !TotalOutrasDespesas = CDbl(txtTotalOutrasDespesas.Text)
                      !TotalBaseISSQN = CDbl(txtTotalBaseISSQN.Text)
                      !TotalISSQN = CDbl(txtTotalISSQN.Text)
                      !TotalProdutos = CDbl(txtTotalNota.Text)
                      !TotalDaNota = CDbl(txtTotalNota.Text)
                      !ID_ModalidadeFrete = cboModalidadeFrete.id
                      !PlacaVeiculo = IIf(Trim(txtPlacaVeiculo.Text) = vbNullString, Null, txtPlacaVeiculo.Text)
                      !EstadoTransportadora = IIf(Trim(txtEstadoTransportadora.Text) = vbNullString, Null, txtEstadoTransportadora.Text)
                      !CodigoANTT = IIf(Trim(txtCodigoANTT.Text) = vbNullString, Null, txtCodigoANTT.Text)
                      !QuantidadeVolumes = IIf(Trim(txtQuantidadeVolumes.Text) = vbNullString, Null, txtQuantidadeVolumes.Text)
                      !Especie = IIf(IsNull(txtEspecie.Text), Null, txtEspecie.Text)
                      !Marca = IIf(IsNull(txtMarca.Text), Null, txtMarca.Text)
                      !Numeracao = IIf(IsNull(txtNumeracao.Text), vbNullString, txtNumeracao.Text)
                      !PesoLiquido = IIf(Trim(txtPesoLiquido.Text) = vbNullString, 0, CDbl(txtPesoLiquido.Text))
                      !PesoBruto = IIf(Trim(txtPesoBruto.Text) = vbNullString, 0, CDbl(txtPesoBruto.Text))
                      !NumeroFatura = IIf(Trim(txtNumeroFatura.Text) = vbNullString, Null, txtNumeroFatura.Text)
                      !ValorOriginalFatura = IIf(Trim(txtValorOriginalFatura.Text) = vbNullString, 0, CDbl(txtValorOriginalFatura.Text))
                      !ValorDescontoFatura = IIf(Trim(txtValorDescontoFatura.Text) = vbNullString, 0, CDbl(txtValorDescontoFatura.Text))
                      !ValorLiquidoFatura = IIf(Trim(txtValorLiquidoFatura.Text) = vbNullString, 0, CDbl(txtValorLiquidoFatura.Text))
                      If txtParcelaDuplicata1.Text <> "" Then !ParcelaDuplicata1 = txtParcelaDuplicata1.Text
                      If txtParcelaDuplicata2.Text <> "" Then !ParcelaDuplicata2 = txtParcelaDuplicata2.Text
                      If txtParcelaDuplicata3.Text <> "" Then !ParcelaDuplicata3 = txtParcelaDuplicata3.Text
                      If txtParcelaDuplicata4.Text <> "" Then !ParcelaDuplicata4 = txtParcelaDuplicata4.Text
                      
                      If txtValorDuplicata1.Text <> "" Then !ValorDuplicata1 = Replace(Replace(txtValorDuplicata1.Text, ".", ""), ",", ".")
                      If txtValorDuplicata2.Text <> "" Then !ValorDuplicata2 = Replace(Replace(txtValorDuplicata2.Text, ".", ""), ",", ".")
                      If txtValorDuplicata3.Text <> "" Then !ValorDuplicata3 = Replace(Replace(txtValorDuplicata3.Text, ".", ""), ",", ".")
                      If txtValorDuplicata4.Text <> "" Then !ValorDuplicata4 = Replace(Replace(txtValorDuplicata4.Text, ".", ""), ",", ".")
                      
                      If ActVencimentoDuplicata1.Text <> "" Then !VencimentoDuplicata1 = ActVencimentoDuplicata1.Text
                      If ActVencimentoDuplicata2.Text <> "" Then !VencimentoDuplicata2 = ActVencimentoDuplicata2.Text
                      If ActVencimentoDuplicata3.Text <> "" Then !VencimentoDuplicata3 = ActVencimentoDuplicata3.Text
                      If ActVencimentoDuplicata4.Text <> "" Then !VencimentoDuplicata4 = ActVencimentoDuplicata4.Text
                      
                      !InformacoesComplementaresContribuinte = IIf(IsNull(txtInformacoesComplementaresContribuinte.Text), vbNullString, txtInformacoesComplementaresContribuinte.Text)
                      !InformacoesComplementaresFisco = IIf(IsNull(txtInformacoesComplementaresFisco.Text), vbNullString, txtInformacoesComplementaresFisco.Text)
                      !NotaReferenciada = IIf(IsNull(txtNotaReferenciada.Text), vbNullString, txtNotaReferenciada.Text)
                      !DataCadastro = actDataEmissao.Text
                      rstNotas.Update
                      rstNotas.Requery
                      If Not Alteracao Then IDNota = CnnConexao.Execute("Select max(ID_NotaFiscal) From Faturamento_NotasFiscais")(0).Value
                        
                      CnnConexao.Execute "Delete * from  Faturamento_NotasFiscaisItens " & _
                                           "Where ID_NotaFiscal = " & IDNota
                        
                      rstNotasItens.Close
                      rstNotasItens.Open SqlViewNotasItens, CnnConexao, adOpenKeyset, adCmdTable
                      S_Message "Gravando os detalhes da Nota Fiscal"
                                With MSHFlexGridProdutos
                                     For CountDetalhes = 1 To .Rows - 1
                                         If Trim(.TextMatrix(CountDetalhes, 1)) <> vbNullString Then
                                               rstNotasItens.AddNew
                                               rstNotasItens!ID_NotaFiscal = IDNota
                                               rstNotasItens!Codigo = .TextMatrix(CountDetalhes, 1)
                                               rstNotasItens!Descricao = .TextMatrix(CountDetalhes, 2)
                                               rstNotasItens!Unidade = .TextMatrix(CountDetalhes, 3)
                                               rstNotasItens!CFOP = .TextMatrix(CountDetalhes, 4)
                                               rstNotasItens!NCM = .TextMatrix(CountDetalhes, 5)
                                               rstNotasItens!AliquotaIBPT = FRetornaAliquotaIBPT(.TextMatrix(CountDetalhes, 5))
                                               rstNotasItens!quantidade = CDbl(.TextMatrix(CountDetalhes, 6))
                                               rstNotasItens!Valor = CDbl(.TextMatrix(CountDetalhes, 7))
                                               rstNotasItens!Desconto = CDbl(.TextMatrix(CountDetalhes, 8))
                                               rstNotasItens!ValorTotal = CDbl(.TextMatrix(CountDetalhes, 9))
                                               If IsNull(rstNotasItens!DataCadastro) Then rstNotasItens!DataCadastro = Date
                                               rstNotasItens.Update
                                            End If
                                        Next
                                 End With
                                 
                        Rem ***********************************************

                        
                      'Atualiza o Codigo da Nota Fiscal em Pedidos
                       CnnConexao.Execute ("Update Vendas_Orcamentos " & _
                                           "Set Vendas_Orcamentos.NotaFiscal= '" & NewNumberNotaFiscal & "'" & _
                                           " , DataNota = '" & actDataEmissao.Text & "'" & _
                                           " Where Vendas_Orcamentos.Contrato = '" & txtContrato.Text & "'")
                       
                       MsgBox "Nota Fiscal lançada com sucesso...", vbExclamation, "Atualização com sucesso.                 "
                       
                       If FlagEmitirNFe Then
                                SArquivoTransmissao
                               'If FlagStatus Then
                                If Len(LblProtocolo.Caption) > 0 Then
                                        CnnConexao.Execute "Update Faturamento_NotasFiscais  " & _
                                                            "set Status = '" & LblStatus.Caption & "'" & _
                                                            ",   Protocolo = '" & LblProtocolo.Caption & "'" & _
                                                            ",   Chave = '" & LblChave.Caption & "'" & _
                                                            ",   DataAutorizacao = '" & Date & "'" & _
                                                            ",   FlagStatus = 1 " & _
                                                            "    Where ID_NotaFiscal =  " & IDNota
                                        
                                        If InStr(UCase(CboNaturezaOperacao.Text), "VENDA") Then
                                           Dim AxTipoLancamento As String
                                           AxTipoLancamento = 1
                                           If txtParcelaDuplicata1.Text <> "" And ActVencimentoDuplicata1.Text <> "" And txtValorDuplicata1.Text <> "" Then
                                                
                                                SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", '" & actDataEmissao.Text & "', " & IDCliente & ", 9, '" & IIf(IsNull(TxtNumeroNFe.Text), Null, TxtNumeroNFe.Text) & "','" & IIf(IsNull(txtParcelaDuplicata1.Text), Null, txtParcelaDuplicata1.Text) & _
                                                                     "',  'AD', " & SubGrupoPadrao & ", " & CDbl(txtValorDuplicata1.Text) & ", '" & ActVencimentoDuplicata1.Text & "', '" & ActVencimentoDuplicata1.Text & "', 'LANCTO. GERADO POR EMISSÃO DE NOTA FISCAL DE VENDA " & TxtNumeroNFe.Text & "', '" & AxTipoLancamento & "'" & ")"
                                                                      
                                                 CnnConexao.Execute SqlView
                                           End If
                                           If txtParcelaDuplicata2.Text <> "" And ActVencimentoDuplicata2.Text <> "" And txtValorDuplicata2.Text <> "" Then
                                                SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", '" & actDataEmissao.Text & "', " & IDCliente & ", 9, '" & IIf(IsNull(TxtNumeroNFe.Text), Null, TxtNumeroNFe.Text) & "','" & IIf(IsNull(txtParcelaDuplicata2.Text), Null, txtParcelaDuplicata2.Text) & _
                                                                     "',  'AD', " & SubGrupoPadrao & ", " & CDbl(txtValorDuplicata2.Text) & ", '" & ActVencimentoDuplicata2.Text & "', '" & ActVencimentoDuplicata2.Text & "', 'LANCTO. GERADO POR EMISSÃO DE NOTA FISCAL DE VENDA " & TxtNumeroNFe.Text & "', '" & AxTipoLancamento & "'" & ")"
                                                                      
                                                 CnnConexao.Execute SqlView
                                           End If
                                           If txtParcelaDuplicata3.Text <> "" And ActVencimentoDuplicata3.Text <> "" And txtValorDuplicata3.Text <> "" Then
                                                SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", '" & actDataEmissao.Text & "', " & IDCliente & ", 9, '" & IIf(IsNull(TxtNumeroNFe.Text), Null, TxtNumeroNFe.Text) & "','" & IIf(IsNull(txtParcelaDuplicata3.Text), Null, txtParcelaDuplicata3.Text) & _
                                                                     "',  'AD', " & SubGrupoPadrao & ", " & CDbl(txtValorDuplicata3.Text) & ", '" & ActVencimentoDuplicata3.Text & "', '" & ActVencimentoDuplicata3.Text & "', 'LANCTO. GERADO POR EMISSÃO DE NOTA FISCAL DE VENDA " & TxtNumeroNFe.Text & "', '" & AxTipoLancamento & "'" & ")"
                                                                      
                                                 CnnConexao.Execute SqlView
                                           End If
                                           If txtParcelaDuplicata4.Text <> "" And ActVencimentoDuplicata4.Text <> "" And txtValorDuplicata4.Text <> "" Then
                                                SqlView = "Insert into Financeiro_Financas (ID_Empresa, DataCadastro, ID_Estabelecimento, ID_TipoDocumento, Documento, NotaFiscal, Tipo, ID_SubGrupo, Valor, DataVencimento, DataPrevisao, Objeto, FlagOperacao) " & _
                                                                   "Values " & _
                                                                   "(" & EmpresaID & ", '" & actDataEmissao.Text & "', " & IDCliente & ", 9, '" & IIf(IsNull(TxtNumeroNFe.Text), Null, TxtNumeroNFe.Text) & "','" & IIf(IsNull(txtParcelaDuplicata4.Text), Null, txtParcelaDuplicata4.Text) & _
                                                                     "',  'AD', " & SubGrupoPadrao & ", " & CDbl(txtValorDuplicata4.Text) & ", '" & ActVencimentoDuplicata4.Text & "', '" & ActVencimentoDuplicata4.Text & "', 'LANCTO. GERADO POR EMISSÃO DE NOTA FISCAL DE VENDA " & TxtNumeroNFe.Text & "', '" & AxTipoLancamento & "'" & ")"
                                                                      
                                                 CnnConexao.Execute SqlView
                                           End If
                                        
                                        End If
                                        
                                End If

                       End If
             'CnnConexao.CommitTrans
                       
                       rstNotas.Close
                       rstNotas.Open SqlViewNotas, CnnConexao, adOpenKeyset, adCmdTable
                       txtAutomatico.Text = IDNota
                       SSTabNotasFiscais.Tab = 7
                       
             End With
GoSToSave:
             S_EndOFMessage
             Exit Sub
             
errGoSToSave:
             'CnnConexao.RollbackTrans
             S_ErroBox "Erro ao gerar a NFe. Há Dados inconsistentes.", "Verifique se há dados em branco.", "Consistencia de Dados..."
End Sub

Private Sub SToNew()
        
        Dim Controles As Control
            
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
            If TypeOf Controles Is ActiveDate Then Controles.Text = vbNullString
        Next
        SSTabNotasFiscais.Tab = 1
        IDNota = 0
        FlagStatus = False
        FlagCancelada = False
        txtSerie.Text = "1"
        txtTotalNota.Text = 0
        txtBaseCalculoIcms.Text = 0
        txtTotalIcms.Text = 0
        txtBaseCalculoST.Text = 0
        txtIcmsST.Text = 0
        txtTotalIS.Text = 0
        txtTotalIPI.Text = 0
        txtTotalPIS.Text = 0
        txtTotalCofins.Text = 0
        txtTotalFrete.Text = 0
        txtTotalSeguro.Text = 0
        txtTotalDesconto.Text = 0
        txtTotalOutrasDespesas.Text = 0
        txtTotalBaseISSQN.Text = 0
        txtTotalISSQN.Text = 0
        txtTotalProdutos.Text = 0
        txtTotalNota.Text = 0
        
        CboTipoOperacao.id = 1
        cboTipoOperacaoDestino.id = 1
        cboFinalidadeEmissao.id = 1
        cboTipoEmissao.id = 1
        CboImpressaoDanfe.id = 1
        cboFormaPagamento.id = 3
        CboConsumidorFinal.id = 2
        CboTipoAtendimento.id = 1
        CboPesquisar.id = 1
        txtHoraEmissao.Text = Format(time, "hh:mm:ss")
        txtHoraSaida.Text = Format(time, "hh:mm:ss")
        LblStatus.Caption = vbNullString
        LblProtocolo.Caption = vbNullString
        LblChave.Caption = vbNullString
        LblProtocoloCancelamento.Visible = False
        LabelProtocoloCancelamento.Visible = False
        ActDataSaida.Text = Date
        actDataEmissao.Text = Date
        CboNaturezaOperacao.id = 400  '69
        
        STitleProdutos
        SSTabNotasFiscais.Tab = 0
        'CaminhoNFe = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFe")
        'CaminhoNFeRetorno = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFeRetorno")
        actDataEmissao.SetFocus
        
End Sub
Private Sub SToNewContrato()
        
        txtTotalNota.Text = 0
        txtBaseCalculoIcms.Text = 0
        txtTotalIcms.Text = 0
        txtBaseCalculoST.Text = 0
        txtIcmsST.Text = 0
        txtTotalIS.Text = 0
        txtTotalIPI.Text = 0
        txtTotalPIS.Text = 0
        txtTotalCofins.Text = 0
        txtTotalFrete.Text = 0
        txtTotalSeguro.Text = 0
        txtTotalDesconto.Text = 0
        txtTotalOutrasDespesas.Text = 0
        txtTotalBaseISSQN.Text = 0
        txtTotalISSQN.Text = 0
        txtTotalProdutos.Text = 0
        txtTotalNota.Text = 0
        
        CboTipoOperacao.id = 1
        cboFinalidadeEmissao.id = 1
        cboTipoEmissao.id = 1
        CboImpressaoDanfe.id = 1
        cboFormaPagamento.id = 3
        CboConsumidorFinal.id = 2
        CboTipoAtendimento.id = 1
        CboCFOP.id = 0
        txtHoraEmissao.Text = Format(time, "hh:mm:ss")
        txtHoraSaida.Text = Format(time, "hh:mm:ss")
      
        ActDataSaida.Text = Date
        actDataEmissao.Text = Date
        STitleProdutos
        actDataEmissao.SetFocus
        
End Sub
Private Sub SToExit()
          Unload Me
End Sub


Private Sub ActVencimentoDuplicata1_GotFocus()
        With ActVencimentoDuplicata1
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimentoDuplicata1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorDuplicata1.SetFocus
End Sub

Private Sub ActVencimentoDuplicata1_LostFocus()
        ActVencimentoDuplicata1.BackColor = IniColorLostFocus
End Sub


Private Sub ActVencimentoDuplicata2_GotFocus()
        With ActVencimentoDuplicata2
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimentoDuplicata2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorDuplicata2.SetFocus
End Sub

Private Sub ActVencimentoDuplicata2_LostFocus()
        ActVencimentoDuplicata2.BackColor = IniColorLostFocus
End Sub
Private Sub ActVencimentoDuplicata3_GotFocus()
        With ActVencimentoDuplicata3
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimentoDuplicata3_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorDuplicata3.SetFocus
End Sub

Private Sub ActVencimentoDuplicata3_LostFocus()
        ActVencimentoDuplicata3.BackColor = IniColorLostFocus
End Sub

Private Sub ActVencimentoDuplicata4_GotFocus()
        With ActVencimentoDuplicata4
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub ActVencimentoDuplicata4_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorDuplicata4.SetFocus
End Sub

Private Sub ActVencimentoDuplicata4_LostFocus()
        ActVencimentoDuplicata4.BackColor = IniColorLostFocus
End Sub

Private Sub CboCFOP_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtUnidadeComercial.SetFocus
End Sub

Private Sub CboConsumidorFinal_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CboTipoAtendimento.SetFocus
End Sub

Private Sub cboFinalidadeEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboTipoOperacaoDestino.SetFocus
End Sub

Private Sub CboFormaPagamento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then actDataEmissao.SetFocus
End Sub

Private Sub CboImpressaoDanfe_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboFormaPagamento.SetFocus
End Sub

Private Sub cboModalidadeFrete_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then cboTransportadora.SetFocus
End Sub

Private Sub CboNaturezaOperacao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
            If CboNaturezaOperacao.id > 0 Then SAlterarCFOPProdutos
            SSTabNotasFiscais.Tab = 1
            txtCnpjCliente.SetFocus
         End If
End Sub

Private Sub CboTipoAtendimento_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then CboNaturezaOperacao.SetFocus
End Sub

Private Sub cboTipoEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CboImpressaoDanfe.SetFocus
End Sub

Private Sub CboTipoOperacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboFinalidadeEmissao.SetFocus
End Sub

Private Sub cboTipoOperacaoDestino_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then cboTipoEmissao.SetFocus
End Sub

Private Sub cmdSearch_Click(Index As Integer)
        With ToolsSensitiveSearchCadastros
            .PassVarWhoForm = Me.Name
            Select Case Index
                     Case 0: .PassVarWhoField = "Clientes"
                     Case 1: .PassVarWhoField = IIf(CboPesquisar.id = 1, "Produtos", "Acessorios")
              End Select
            .Show
        End With
                    

End Sub



Private Sub txtBaseCalculoReduzidaICMS_GotFocus()
        With txtBaseCalculoReduzidaICMS
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseCalculoReduzidaICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtBaseCalculoReduzidaICMS.Text <> vbNullString Then
                 txtBaseCalculoReduzidaICMS.Text = Format(txtBaseCalculoReduzidaICMS, cMaskCurrency)
            Else
                   txtBaseCalculoReduzidaICMS.Text = "0,00"
            End If
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtBaseCalculoReduzidaICMS_LostFocus()
        txtBaseCalculoReduzidaICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtBaseCalculoST_GotFocus()
        With txtBaseCalculoST
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtBaseCalculoST_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
          If txtBaseCalculoST.Text <> vbNullString Then
               txtBaseCalculoST.Text = Format(txtBaseCalculoST, cMaskCurrency)
          Else
                 txtBaseCalculoST.Text = "0,00"
          End If
          txtIcmsST.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub txtBaseCalculoST_LostFocus()
         txtBaseCalculoST.BackColor = IniColorLostFocus
End Sub

Private Sub txtHoraEmissao_GotFocus()
         With txtHoraEmissao
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtHoraEmissao_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then ActDataSaida.SetFocus
End Sub

Private Sub txtHoraEmissao_LostFocus()
         txtHoraEmissao.BackColor = IniColorLostFocus
End Sub


Private Sub txtHoraSaida_GotFocus()
        With txtHoraSaida
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtHoraSaida_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then CboConsumidorFinal.SetFocus
End Sub

Private Sub txtHoraSaida_LostFocus()
        txtHoraSaida.BackColor = IniColorLostFocus
End Sub

Private Sub MaskCepCliente_LostFocus()
        MaskCepCliente.BackColor = IniColorLostFocus
End Sub


Private Sub MSHFlexGridProdutos_DblClick()
        Dim xExcluir As String

        With MSHFlexGridProdutos
             txtLinha.Text = .Row
             TxtProduto.Text = .TextMatrix(.Row, 1)
             txtDescricaoProduto.Text = .TextMatrix(.Row, 2)
             txtUnidadeComercial.Text = .TextMatrix(.Row, 3)
             CboCFOP.Text = .TextMatrix(.Row, 4)
             txtNCM.Text = .TextMatrix(.Row, 5)
             txtQuantidadeProduto.Text = .TextMatrix(.Row, 6)
             txtValorUnitarioProduto.Text = .TextMatrix(.Row, 7)
             txtValorDescontoProduto.Text = .TextMatrix(.Row, 8)
             txtValorTotalProduto.Text = .TextMatrix(.Row, 9)
        End With

GoMSHFlexGrid:
         S_EndOFMessage
End Sub



Private Sub txtCidadeCliente_GotFocus()
         With txtCidadeCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCidadeCliente_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then txtEstadoCliente.SetFocus
End Sub

Private Sub txtCidadeCliente_LostFocus()
        txtCidadeCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCnpjCliente_GotFocus()
        With txtCnpjCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCnpjCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
                If txtCnpjCliente.Text <> vbNullString Then SDadosClientes True
                txtRazaoSocialCliente.SetFocus
        End If
End Sub

Private Sub txtCnpjCliente_LostFocus()
        txtCnpjCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtCodigoANTT_GotFocus()
        With txtCodigoANTT
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCodigoANTT_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtQuantidadeVolumes.SetFocus
End Sub

Private Sub txtCodigoANTT_LostFocus()
        txtCodigoANTT.BackColor = IniColorLostFocus
End Sub




Private Sub txtContrato_Change()
            txtContrato.Text = F_Zero(txtContrato.Text, 5)
            SDadosContrato
         
            Rem *** CARREGANDO DADOS DO CONTRATO ***
            Dim rstDadosContrato As New ADODB.Recordset
            Dim cmdDadosContrato As New ADODB.Command
            
            Set cmdDadosContrato.ActiveConnection = CnnConexao
                cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
            Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
            With rstDadosContrato
                   STitleProdutos
                   If .RecordCount > 0 Then
                       txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                       IDCliente = !ID_Cliente
                       IDObra = !ID_Obra
                   End If
            End With
            
            SEquipamentosContrato
            SAlterarCFOPProdutosNotaRetorno
            actDataEmissao.SetFocus
            
       
            S_EndOFMessage
End Sub

Private Sub txtEmailCliente_GotFocus()
        With txtEmailCliente
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEmailCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabNotasFiscais.Tab = 2
           TxtProduto.SetFocus
        End If
End Sub

Private Sub txtEmailCliente_LostFocus()
        txtEmailCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtEstadoCliente_GotFocus()
         With txtEstadoCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtPaisCliente.SetFocus
End Sub

Private Sub txtEstadoCliente_LostFocus()
        txtEstadoCliente.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstadoTransportadora_GotFocus()
        With txtEstadoTransportadora
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtEstadoTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCodigoANTT.SetFocus
End Sub

Private Sub txtEstadoTransportadora_LostFocus()
        txtEstadoTransportadora.BackColor = IniColorLostFocus
End Sub

Private Sub txtInscricaoEstadualCliente_GotFocus()
        With txtInscricaoEstadualCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoEstadualCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtInscricaoSuframaCliente.SetFocus
End Sub

Private Sub txtInscricaoEstadualCliente_LostFocus()
        txtInscricaoEstadualCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtInscricaoSuframaCliente_GotFocus()
        With txtInscricaoSuframaCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtInscricaoSuframaCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtEmailCliente.SetFocus
End Sub

Private Sub txtInscricaoSuframaCliente_LostFocus()
        txtInscricaoSuframaCliente.BackColor = IniColorLostFocus
End Sub



Private Sub TxtNCM_GotFocus()
        With txtNCM
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtNCM_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FNotas("NCM") Then txtQuantidadeProduto.SetFocus
        End If
End Sub

Private Sub TxtNCM_LostFocus()
        txtNCM.BackColor = IniColorLostFocus
End Sub



Private Sub txtNotaReferenciada_GotFocus()
        With txtNotaReferenciada
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNotaReferenciada_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtPesoLiquido.SetFocus
End Sub

Private Sub txtNotaReferenciada_LostFocus()
        txtNotaReferenciada.BackColor = IniColorLostFocus
End Sub

Private Sub txtNumeracao_GotFocus()
        With txtNumeracao
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNumeracao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPesoLiquido.SetFocus
End Sub

Private Sub txtNumeracao_LostFocus()
       txtNumeracao.BackColor = IniColorLostFocus
End Sub




Private Sub txtNumeroFatura_GotFocus()
        With txtNumeroFatura
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNumeroFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtValorOriginalFatura.SetFocus
End Sub

Private Sub txtNumeroFatura_LostFocus()
        txtNumeroFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtOrdemServico_Change()
            
            SDadosOrdemServico
            SPecasOrdemServico txtOrdemServico.Text
            actDataEmissao.SetFocus
End Sub

Private Sub SDadosOrdemServico()
On Error Resume Next

         SToNewContrato
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosPedidosVenda As New ADODB.Recordset
         Dim cmdDadosPedidosVenda As New ADODB.Command
         
         Set cmdDadosPedidosVenda.ActiveConnection = CnnConexao
             cmdDadosPedidosVenda.CommandText = "SP_ReturnDadosOrdemServico"
         Set rstDadosPedidosVenda = cmdDadosPedidosVenda.Execute(, txtOrdemServico.Text, adCmdStoredProc)
         With rstDadosPedidosVenda
                If .RecordCount > 0 Then
                    IDCliente = !ID_Cliente
                    txtCnpjCliente = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                    txtRazaoSocialCliente = IIf(IsNull(!Nome), vbNullString, !Nome)
                    txtInscricaoEstadualCliente = IIf(IsNull(!InscricaoEstadual), vbNullString, !InscricaoEstadual)
                    txtInscricaoSuframaCliente = vbNullString
                    txtEmailCliente.Text = IIf(IsNull(!email), vbNullString, !email)
                    txtLogradouroCliente.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtNumeroCliente.Text = IIf(IsNull(!numero), vbNullString, !numero)
                    txtComplementoCliente.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    MaskCepCliente.Text = IIf(IsNull(!cep), vbNullString, !cep)
                    txtTelefoneCliente.Text = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                    txtCidadeCliente.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstadoCliente.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtPaisCliente.Text = "BRASIL"
                End If
         End With
         S_EndOFMessage
End Sub
Private Sub SPecasOrdemServico(argID As Long)
On Error GoTo ErrorPecasOrdemServico

        Dim rstLoadPecas As New ADODB.Recordset
        Dim cmdLoadPecas As New ADODB.Command
         
        STitleProdutos
         
        Set cmdLoadPecas.ActiveConnection = CnnConexao
            cmdLoadPecas.CommandText = "SP_ReturnOrdemServicoPecas"
        Set rstLoadPecas = cmdLoadPecas.Execute(, argID, adCmdStoredProc)
        With rstLoadPecas
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   
                   Do While Not .EOF
                       If !ID_Peca > 0 Then
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Peca
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = "5.102"
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), vbNullString, !quantidade)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!ValorUnitario), 0, !ValorUnitario), cMaskCurrency)
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                            MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!ValorTotal), 0, !ValorTotal), cMaskCurrency)
                            MSHFlexGridProdutos.AddItem vbNullString
                       End If
                       .MoveNext
                   Loop
                End If
                .Close
                Set rstLoadPecas = Nothing
                Set cmdLoadPecas = Nothing
         End With
         SCalculoNota
         
ErrorPecasOrdemServico:

End Sub
Private Sub txtPaisCliente_GotFocus()
        With txtPaisCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPaisCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           SSTabNotasFiscais.Tab = SSTabNotasFiscais.Tab + 1
           TxtProduto.SetFocus
        End If
End Sub


Private Sub txtParcelaDuplicata1_GotFocus()
        With txtParcelaDuplicata1
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtParcelaDuplicata1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActVencimentoDuplicata1.SetFocus
End Sub

Private Sub txtParcelaDuplicata1_LostFocus()
         txtParcelaDuplicata1.BackColor = IniColorLostFocus
End Sub

Private Sub txtParcelaDuplicata2_GotFocus()
         With txtParcelaDuplicata2
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtParcelaDuplicata2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActVencimentoDuplicata2.SetFocus
End Sub

Private Sub txtParcelaDuplicata2_LostFocus()
        txtParcelaDuplicata2.BackColor = IniColorLostFocus
End Sub

Private Sub txtParcelaDuplicata3_GotFocus()
         With txtParcelaDuplicata3
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtParcelaDuplicata3_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActVencimentoDuplicata3.SetFocus
End Sub

Private Sub txtParcelaDuplicata3_LostFocus()
        txtParcelaDuplicata3.BackColor = IniColorLostFocus
End Sub

Private Sub txtParcelaDuplicata4_GotFocus()
         With txtParcelaDuplicata4
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtParcelaDuplicata4_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then ActVencimentoDuplicata4.SetFocus
End Sub

Private Sub txtParcelaDuplicata4_LostFocus()
        txtParcelaDuplicata4.BackColor = IniColorLostFocus
End Sub

Private Sub txtPedidoVenda_Change()
            
            SDadosPedidosVenda
            SEquipamentosPedidoVenda
            actDataEmissao.SetFocus
       
            S_EndOFMessage
End Sub

Private Sub TxtProduto_GotFocus()
         With TxtProduto
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If TxtProduto.Text <> vbNullString Then SDadosProdutos
           CboCFOP.SetFocus
        End If
End Sub

Private Sub txtProduto_LostFocus()
         TxtProduto.BackColor = IniColorLostFocus
End Sub


Private Sub txtQuantidadeProduto_GotFocus()
         With txtQuantidadeProduto
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadeProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtQuantidadeProduto.Text = vbNullString Then txtQuantidadeProduto.Text = 1
            txtQuantidadeProduto.Text = Format(txtQuantidadeProduto.Text, cMaskCurrency)
            txtValorUnitarioProduto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub


Private Sub txtQuantidadeProduto_LostFocus()
            txtQuantidadeProduto.BackColor = IniColorLostFocus
            SCalculaTotalProduto
End Sub

Private Sub txtQuantidadeVolumes_GotFocus()
        With txtQuantidadeVolumes
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtQuantidadeVolumes_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEspecie.SetFocus
End Sub

Private Sub txtQuantidadeVolumes_LostFocus()
        txtQuantidadeVolumes.BackColor = IniColorLostFocus
End Sub

Private Sub txtRazaoSocialCliente_GotFocus()
        With txtRazaoSocialCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtRazaoSocialCliente_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtInscricaoEstadualCliente.SetFocus
End Sub

Private Sub txtRazaoSocialCliente_LostFocus()
        txtRazaoSocialCliente.BackColor = IniColorLostFocus
End Sub


Private Sub txtReducaoBaseCalculoICMS_GotFocus()
        With txtReducaoBaseCalculoICMS
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With

End Sub

Private Sub txtReducaoBaseCalculoICMS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
          If txtReducaoBaseCalculoICMS.Text <> vbNullString Then
              txtBaseCalculoReduzidaICMS = CDbl(txtBaseCalculoIcms.Text) - (CDbl(txtBaseCalculoIcms.Text) - CDbl(txtReducaoBaseCalculoICMS.Text) - CDbl(txtReducaoBaseCalculoICMS.Text) / 100)
              txtReducaoBaseCalculoICMS.Text = Format(txtReducaoBaseCalculoICMS, cMaskCurrency)
          Else
                txtReducaoBaseCalculoICMS.Text = "0,00"
          End If
          txtBaseCalculoReduzidaICMS.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub



Private Sub txtReducaoBaseCalculoICMS_LostFocus()
        txtReducaoBaseCalculoICMS.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefoneCliente_GotFocus()
         With txtTelefoneCliente
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefoneCliente_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtCidadeCliente.SetFocus
End Sub

Private Sub txtTelefoneCliente_LostFocus()
        txtTelefoneCliente.BackColor = IniColorLostFocus
End Sub


Private Sub butTable_Click(Index As Integer)
        Select Case Index
               Case 0: pToSearchGenerality(1) = "Eventos_Pedidos": pToSearchGenerality(3) = "Pedido"
               Case 1: pToSearchGenerality(1) = "Cadastro_Produtos": pToSearchGenerality(3) = "Descricao"
        End Select
        pToSearchGenerality(2) = Me.Name
        
'        ToolsToSearchSimple.Show
End Sub

Private Sub actDataEmissao_GotFocus()
        actDataEmissao.SelLength = Len(actDataEmissao.Text)
        actDataEmissao.BackColor = IniColorGoFocus
End Sub

Private Sub actDataEmissao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtHoraEmissao.SetFocus
End Sub

Private Sub actDataEmissao_LostFocus()
        actDataEmissao.BackColor = IniColorLostFocus
End Sub


Private Sub ActDataSaida_GotFocus()
        ActDataSaida.SelLength = Len(ActDataSaida.Text)
        ActDataSaida.BackColor = IniColorGoFocus
End Sub

Private Sub ActDataSaida_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtHoraSaida.SetFocus
End Sub

Private Sub ActDataSaida_LostFocus()
        ActDataSaida.BackColor = IniColorLostFocus
End Sub

Private Sub cboTransportadora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtPlacaVeiculo.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF5: SToSearch
               Case vbKeyF6: SToCancelarNFe
               Case vbKeyF7: SToSave
               Case vbKeyF8: SToNew
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errCliente
                        
        S_Message "Acionando Janela de Notas Fiscais..."
                  Let VersaoWin = "Emissão Nfe"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_BackColor Me
                  SSTabNotasFiscais.Tab = 0
                  Me.Top = 100
                  Show
                        
        S_Message "Verificando existencia da tabela"
                 FlagEstoque = F_ResearchTables("Faturamento_NotasFiscais")

        S_Message "Verificando se existe arquivo..."
                If Not FlagEstoque Then
                   S_ErroBox "Tabela não existe...", _
                             "A tabela de Notas Fiscais não existe no banco de dados atual...", _
                             "Verificação de Tabelas..."
                   Exit Sub
                End If

               'Dados da Empresa
                Set cmdEmpresa.ActiveConnection = CnnConexao
                    cmdEmpresa.CommandText = "SP_ReturnCadastroEmpresas"
                Set rstEmpresa = cmdEmpresa.Execute(, Array(EmpresaID), adCmdStoredProc)
                With rstEmpresa
                      If .RecordCount > 0 Then
                         .MoveFirst
                      End If
                End With
        
        
                Let SqlViewNotas = "Select * From  Faturamento_NotasFiscais " & _
                                   "Where ((Faturamento_NotasFiscais.FlagExclusao)=False) " & _
                                   "Order By Faturamento_NotasFiscais.NotaFiscal"
                                   
                Let SqlViewNotasItens = "Select * From  Faturamento_NotasFiscaisItens " & _
                                   "Where ((Faturamento_NotasFiscaisItens.FlagExclusao)=False) "
                        
        S_Message "Abrindo tabela de Notas Fiscais..."
                  rstNotas.Open SqlViewNotas, CnnConexao, adOpenKeyset, adCmdTable
                  rstNotasItens.Open SqlViewNotasItens, CnnConexao, adOpenKeyset, adCmdTable
        'STitleDuplicatas
        STitleProdutos
        SCombos
        SToNew
        
        S_Message "Configuração local..."
        CaminhoNFe = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFe")
        CaminhoNFeRetorno = F_ReadINI(App.Path & "\Inicializador.ini", "Path", "NFeRetorno")
        CaminhoNFe = CaminhoNFe '+ F_Zero(CStr(Month(Date)), 2) + CStr(Year(Date))
        fVerificaCriaPasta CaminhoNFe
        CaminhoNFeRetorno = CaminhoNFeRetorno ' + F_Zero(CStr(Month(Date)), 2) + CStr(Year(Date))
        fVerificaCriaPasta CaminhoNFeRetorno
        SConfigurarAmbiente
        ActDataSaida.Text = Date
        actDataEmissao.Text = IIf(IniToShowDatesAutomatic, Date, vbNullString)
        actDataEmissao.SetFocus
   
        S_EndOFMessage
errCliente:
          Exit Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        
        rstNotas.Close
        Set rstNotas = Nothing
        rstNotasItens.Close
        Set rstNotasItens = Nothing
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToCancelarNFe
               Case "keySearch": SToSearch
        End Select
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        Select Case Index
               Case 0: SToExit
               Case 1: SToCancelarNFe
               Case 2: SToSearch
               Case 3: SToSave
               Case 4: SToNew
              'Case 5: SToReprocessarNota
               Case 7: SIncluirProduto
               Case 8: SRemoverProduto
               Case 12: SToReimprimirNFe
        End Select
End Sub
Private Sub SToReimprimirNFe()

        On Error Resume Next
        
        If LblChave.Caption = vbNullString Then
                S_ErroBox "Nota Fiscal não autorizada, não pode ser reimpressa.", _
                          "Só é possivel reimprimir uma Nota autorizada.", _
                          "Validação de dados."
                Exit Sub
        End If
        resposta = downloadNFeAndSave(LblChave.Caption, Ambiente, "P", CaminhoNFe, True)
        
ErrorReimprimeNFe:
        S_EndOFMessage
End Sub
Private Sub LerRetornoTXT()
        
'        Dim ResultadoRetorno As String
'        Dim Dados() As String
'        Dim arq As String
'        Dim n As Long
'        Dim conteudo As String
'        Dim linhas() As String
'        Dim penúltima As Integer
'        Dim penultima As String
'        Dim Ultimos10caracteres As String
'        Dim msg As String
'        arq = "C:\VB6\Fontes\Locacao\Lider\Nfe\NF 1-1A.txt"
'
'        Nfe = F_Zero(Nfe, 5)
'        ResultadoRetorno = Dir$(CaminhoNFeRetorno & "NF" & Nfe & ".txt")
'        If ResultadoRetorno <> "" Then Kill CaminhoNFeRetorno & "*.txt"
'
'        n = FreeFile()
'        Open arq For Input As #n
'            conteudo = Input(LOF(n), n)
'        Close #n
'        linhas = Split(conteudo, vbCrLf)
'        penultima = linhas(UBound(linhas) - 1)
'        Dados = Split(penultima, "|")
'        LblStatus.Caption = Dados(4)
'        LblProtocolo.Caption = Dados(1)
'        LblChave.Caption = Dados(5)
      ' Ultimos10caracteres = Right(penultima, 10)
End Sub
Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
           With rstNotas
                  If .RecordCount > 0 Then .MoveFirst
                  .Find "ID_NotaFiscal = " & txtAutomatico.Text & ""
                  If Not .EOF Then SToLoad
           End With
        End If
        S_EndOFMessage
End Sub

Private Sub txtBaseCalculoIcms_GotFocus()
        txtBaseCalculoIcms.SelLength = Len(txtBaseCalculoIcms.Text)
        txtBaseCalculoIcms.BackColor = IniColorGoFocus
End Sub

Private Sub txtBaseCalculoIcms_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If txtBaseCalculoIcms.Text <> vbNullString Then
              txtBaseCalculoIcms.Text = Format(txtBaseCalculoIcms, cMaskCurrency)
          Else
                txtBaseCalculoIcms.Text = "0,00"
          End If
          txtTotalIcms.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub txtBaseCalculoIcms_LostFocus()
        txtBaseCalculoIcms.BackColor = IniColorLostFocus
End Sub

Private Sub TxtEspecie_GotFocus()
        txtEspecie.SelLength = Len(txtEspecie.Text)
        txtEspecie.BackColor = IniColorGoFocus
End Sub

Private Sub TxtEspecie_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtMarca.SetFocus
End Sub

Private Sub TxtEspecie_LostFocus()
        txtEspecie.BackColor = IniColorLostFocus
End Sub

Private Sub TxtMarca_GotFocus()
        With txtMarca
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub TxtMarca_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumeracao.SetFocus
End Sub

Private Sub TxtMarca_LostFocus()
        txtMarca.BackColor = IniColorLostFocus
End Sub


Private Sub txtTotalDesconto_GotFocus()
        With txtTotalDesconto
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalDesconto_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If txtTotalDesconto.Text <> vbNullString Then
                txtTotalDesconto.Text = Format(txtTotalDesconto, cMaskCurrency)
          Else
                txtTotalDesconto.Text = "0,00"
          End If
          txtTotalOutrasDespesas.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub txtTotalDesconto_LostFocus()
        If txtTotalDesconto.Text = vbNullString Then txtTotalDesconto.Text = 0
         txtTotalDesconto.BackColor = IniColorLostFocus
End Sub


Private Sub txtTotalIS_GotFocus()
        With txtTotalIS
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalIS_KeyPress(KeyAscii As Integer)
      If KeyAscii = vbKeyReturn Then
          If txtTotalIS.Text <> vbNullString Then
                txtTotalIS.Text = Format(txtTotalIS, cMaskCurrency)
          Else
                txtTotalIS.Text = "0,00"
          End If
          txtTotalIPI.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
End Sub

Private Sub txtTotalIS_LostFocus()
         txtTotalIS.BackColor = IniColorLostFocus
End Sub


Private Sub txtTotalOutrasDespesas_GotFocus()
        With txtTotalOutrasDespesas
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalOutrasDespesas_KeyPress(KeyAscii As Integer)
       If KeyAscii = vbKeyReturn Then
          If txtTotalOutrasDespesas.Text <> vbNullString Then
                txtTotalOutrasDespesas.Text = Format(txtTotalOutrasDespesas, cMaskCurrency)
          Else
                txtTotalOutrasDespesas.Text = "0,00"
          End If
          txtQuantidadeVolumes.SetFocus
       ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
       End If
       
End Sub

Private Sub txtTotalOutrasDespesas_LostFocus()
        If txtTotalOutrasDespesas.Text = vbNullString Then txtTotalOutrasDespesas.Text = 0
        txtTotalOutrasDespesas.BackColor = IniColorLostFocus
        SCalculoNota
End Sub


Private Sub txtPesoBruto_GotFocus()
        txtPesoBruto.SelLength = Len(txtPesoBruto.Text)
        txtPesoBruto.BackColor = IniColorGoFocus
End Sub

Private Sub txtPesoBruto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtPesoBruto.Text <> vbNullString Then
                  txtPesoBruto.Text = Format(txtPesoBruto.Text, cMaskCurrencyEstoque)
             Else
                  txtPesoBruto.Text = "0,00"
             End If
             SSTabNotasFiscais.Tab = 5
             txtNumeroFatura.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtPesoBruto_LostFocus()
        txtPesoBruto.BackColor = IniColorLostFocus
End Sub

Private Sub txtPesoLiquido_GotFocus()
        txtPesoLiquido.SelLength = Len(txtPesoBruto.Text)
        txtPesoLiquido.BackColor = IniColorGoFocus
End Sub

Private Sub txtPesoLiquido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtPesoLiquido.Text <> vbNullString Then
                  txtPesoLiquido.Text = Format(txtPesoLiquido.Text, cMaskCurrencyEstoque)
             Else
                  txtPesoLiquido.Text = "0,00"
             End If
             txtPesoBruto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtPesoLiquido_LostFocus()
        txtPesoLiquido.BackColor = IniColorLostFocus
End Sub

Private Sub TxtPlacaVeiculo_GotFocus()
        txtPlacaVeiculo.SelLength = Len(txtPlacaVeiculo.Text)
        txtPlacaVeiculo.BackColor = IniColorGoFocus
End Sub

Private Sub TxtPlacaVeiculo_KeyPress(KeyAscii As Integer)
            If KeyAscii = vbKeyReturn Then txtEstadoTransportadora.SetFocus
End Sub

Private Sub TxtPlacaVeiculo_LostFocus()
            txtPlacaVeiculo.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalFrete_GotFocus()
        With txtTotalFrete
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalFrete_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtTotalFrete.Text <> vbNullString Then
                 txtTotalFrete.Text = Format(txtTotalFrete.Text, cMaskCurrency)
                 txtTotalNota.Text = Format(CDbl(txtTotalNota.Text) + CDbl(txtTotalFrete.Text), cMaskCurrency)
            Else
                 txtTotalFrete.Text = "0,00"
            End If
            txtTotalSeguro.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtTotalFrete_LostFocus()
        If txtTotalFrete.Text = vbNullString Then txtTotalFrete.Text = 0
        txtTotalFrete.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalIcms_GotFocus()
        With txtTotalIcms
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalIcms_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtTotalIcms.Text <> vbNullString Then
                  txtTotalIcms.Text = Format(txtTotalIcms, cMaskCurrency)
            Else
                  txtTotalIcms.Text = "0,00"
            End If
            txtPlacaVeiculo.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtTotalIcms_LostFocus()
        txtTotalIcms.BackColor = IniColorLostFocus
End Sub


Private Sub txtTotalPIS_GotFocus()
        With txtTotalPIS
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalPIS_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtTotalPIS.Text <> vbNullString Then
                txtTotalPIS.Text = Format(txtTotalPIS, cMaskCurrency)
            Else
                txtTotalPIS.Text = "0,00"
            End If
            txtTotalCofins.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtTotalPIS_LostFocus()
        txtTotalPIS.BackColor = IniColorLostFocus
End Sub

Private Sub txtTotalSeguro_GotFocus()
        With txtTotalSeguro
            .SelLength = .MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTotalSeguro_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtTotalSeguro.Text <> vbNullString Then
                txtTotalSeguro.Text = Format(txtTotalSeguro, cMaskCurrency)
            Else
                txtTotalSeguro.Text = "0,00"
            End If
            txtTotalDesconto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtTotalSeguro_LostFocus()
        If txtTotalSeguro.Text = vbNullString Then txtTotalSeguro.Text = 0
        txtTotalSeguro.BackColor = IniColorLostFocus
End Sub

Private Sub SArquivoTransmissao()
        
    On Error GoTo SArquivoERRO
    
    Dim vBC As Double
    Dim vIcms As Double
    Dim vObs As String
    Dim AxCidade As String
    Dim CodigoAleatorio As String
    Dim CNF As String
    Dim pknItem As String
    Dim IE As String
    Dim ChaveNFe As String
    Dim NumeroNota As String
    Dim ResultadoNotaConcluidos As String
    Dim EmpresaIsenta As String
    Dim EhDevolucao As String
    Dim RegimeTributario As String
    
    If Left(EmpresaNome, 2) = "WG" Then
        RegimeTributario = "3"
    Else
        RegimeTributario = "1"
    End If
     
   'Dados da Empresa
    Set cmdEmpresa.ActiveConnection = CnnConexao
        cmdEmpresa.CommandText = "SP_ReturnCadastroEmpresas"
    Set rstEmpresa = cmdEmpresa.Execute(, Array(EmpresaID), adCmdStoredProc)
    With rstEmpresa
          If .RecordCount > 0 Then
             .MoveFirst
          End If
    End With

    'Dados do Cliente
    Dim rstCliente As New ADODB.Recordset
    Dim cmdCliente As New ADODB.Command
    Dim axNumero As String
    Dim axComplemento As String
    Set cmdCliente.ActiveConnection = CnnConexao
        cmdCliente.CommandText = "SP_ReturnCadastroClientes"
    Set rstCliente = cmdCliente.Execute(, IDCliente, adCmdStoredProc)
    With rstCliente
          If .RecordCount > 0 Then
             .MoveFirst
          End If
          If Not IsNull(!Complemento) Then
             axComplemento = F_ChangerAccent(!Complemento)
          Else
             axComplemento = ""
          End If
          If IsNull(!numero) Then
              axNumero = 0
          Else
             axNumero = !numero
          End If
    End With
    If InStr(CboNaturezaOperacao.Text, "Devolução") = 0 Then
       EhDevolucao = "1"
    Else
       EhDevolucao = "4"
    End If
    'Ambiente = "2"     '1 produção   2 homologação
    
     
    'aqui Estancio o arquivo na memoria
        Number = FreeFile
        'Aqui abro o arquivo para inserir as linha no mesmo
        
        Resultado = Dir$(CaminhoNFe & "NF" & TxtNumeroNFe.Text & ".txt")
        If Resultado <> "" Then Kill CaminhoNFe & "*.txt"
        
        'Se a nota estiver em concluidos, apaga tbem
        ResultadoNotaConcluidos = Dir$(CaminhoNFeRetorno & "NF" & TxtNumeroNFe.Text & ".txt")
        If ResultadoNotaConcluidos <> "" Then Kill CaminhoNFeRetorno & "NF" & TxtNumeroNFe.Text & ".txt"
        
        TxtNumeroNFe.Text = F_Zero(TxtNumeroNFe.Text, 5)
        Open CaminhoNFe & "NF" & TxtNumeroNFe.Text & ".txt" For Append As #Number
        
        pknItem = "35"
        CNF = FcNF
        If IsNull(rstCliente!InscricaoEstadual) Or rstCliente!InscricaoEstadual = "ISENTO" Then
             IE = ""
             EmpresaIsenta = "9"
         Else
             IE = F_OnlyNumbers(rstCliente!InscricaoEstadual)
             EmpresaIsenta = "1"
         End If
         NumeroNota = CInt(TxtNumeroNFe.Text)
        ' HoraAtual = Format(F, "Long Time")
         txtHoraEmissao.Text = Format(txtHoraEmissao.Text, "Long Time")
         txtHoraSaida.Text = Format(txtHoraSaida.Text, "Long Time")
         
         ChaveNFe = CriaChaveNFe("35", Mid(actDataEmissao.Text, 9, 2), Mid(actDataEmissao.Text, 4, 2), F_OnlyNumbers(rstEmpresa!CNPJ), "55", "0", TxtNumeroNFe.Text, "1", CNF)
        
        'Abaixo estou inserindo as linhas no meu arquivo
        Print #Number, "NOTAFISCAL|1"       '
        Print #Number, "A|4.00|NFe"        '& ChaveNFe & "|"
       'Print #Number, "B|35||" & Left(F_ChangerAccent(CboNaturezaOperacao.Text), 60) & "||55|" & txtSerie.Text & "|" & NumeroNota & "|" & Format(actDataEmissao.Text, "YYYY-MM-DD") & "T" & txtHoraEmissao.Text & IIf(HorarioDeVerao, "-02:00", "-03:00") & "|" & Format(ActDataSaida.Text, "YYYY-MM-DD") & "T" & txtHoraSaida.Text & IIf(HorarioDeVerao, "-02:00", "-03:00") & "|1|" & IIf(CboTipoOperacao.Text = "1 - Saida", "1", "0") & "|" & rstEmpresa!CodigoIBGE & "|1|1||" & Ambiente & "|" & Left(cboFinalidadeEmissao.Text, 1) & "|0|4.0|||" & Left(CboConsumidorFinal.Text, 1) & "|9|"
        Print #Number, "B|35||" & Left(F_ChangerAccent(CboNaturezaOperacao.Text), 60) & "||55|" & txtSerie.Text & "|" & NumeroNota & "|" & Format(actDataEmissao.Text, "YYYY-MM-DD") & "T" & txtHoraEmissao.Text & IIf(HorarioDeVerao, "-02:00", "-03:00") & "|" & Format(ActDataSaida.Text, "YYYY-MM-DD") & "T" & txtHoraSaida.Text & IIf(HorarioDeVerao, "-02:00", "-03:00") & "|" & Left(cboTipoOperacaoDestino.Text, 1) & "|" & IIf(CboTipoOperacao.Text = "1 - Saida", "1", "0") & "|" & rstEmpresa!CodigoIBGE & "|1|1||" & Ambiente & "|" & Left(cboFinalidadeEmissao.Text, 1) & "|0|4.0|||" & Left(CboConsumidorFinal.Text, 1) & "|0|"
        If Left(cboFinalidadeEmissao.Text, 1) = "4" And Len(Trim(txtNotaReferenciada.Text)) > 0 Then
            Print #Number, "B13|" & txtNotaReferenciada.Text & "|"
        End If
        If InStr(CboNaturezaOperacao.Text, "Devolução") = 0 And txtNotaReferenciada.Text <> "" Then
           Print #Number, "BA|"
           Print #Number, "BA02|" & txtNotaReferenciada.Text
        End If
        Print #Number, "C|" & F_ChangerAccent(rstEmpresa!Nome) & "|" & F_ChangerAccent(rstEmpresa!Fantasia) & "|" & F_OnlyNumbers(rstEmpresa!InscricaoEstadual) & "| | | |" & RegimeTributario & "|"
      ' Print #Number, "C|NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL||626793769110| | | |1|"
        Print #Number, "C02|" & F_OnlyNumbers(rstEmpresa!CNPJ) & "|"
        Print #Number, "C05|" & F_ChangerAccent(rstEmpresa!Endereco) & "|" & rstEmpresa!numero & "||" & F_ChangerAccent(rstEmpresa!Bairro) & "|" & rstEmpresa!CodigoIBGE & "|" & F_ChangerAccent(rstEmpresa!Cidade) & "|" & rstEmpresa!Estado & "|" & F_OnlyNumbers(rstEmpresa!cep) & "|1058|BRASIL|" & F_OnlyNumbers(Left(rstEmpresa!Telefone, 13)) & "|"
        
        'para testes alterar
        'CNPJ = 99999999000191
        'Nome do Cliente = NF-E EMITIDA EM AMBIENTE DE HOMOGACAO - SEM VALOR FISCAL
        'IE = branco
        'linha correta
        
'        If Len(Trim(IE)) > 0 Then
'              Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) & "|1|" & IE & "|" & txtInscricaoSuframaCliente.Text & "||" & txtEmailCliente.Text & "|"
'        Else
'              Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) &                   "|2|||||"
'              Print #Number, "E|NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL|2||" & txtInscricaoSuframaCliente.Text & "||" & F_ChangerAccent(txtEmailCliente.Text) & "|"
'        End If

        'linha para testes
        
        If Len(Trim(rstCliente!CNPJ)) >= 18 Then
              Print #Number, "E|" & IIf(Ambiente = "2", "NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL", F_ChangerAccent(rstCliente!Nome)) & "|" & IE & "|" & txtInscricaoSuframaCliente.Text & "|" & F_ChangerAccent(txtEmailCliente.Text) & "|" & EmpresaIsenta & "||"
              Print #Number, "E02|" & F_OnlyNumbers(rstCliente!CNPJ) & "|"
        Else
             'Print #Number, "E|NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL|2||" & txtInscricaoSuframaCliente.Text & "||" & F_ChangerAccent(txtEmailCliente.Text) & "|"
              'Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) & "|2||" & txtInscricaoSuframaCliente.Text & "||" & F_ChangerAccent(txtEmailCliente.Text) & "|"
              Print #Number, "E|" & F_ChangerAccent(rstCliente!Nome) & "|" & IE & "|" & txtInscricaoSuframaCliente.Text & "|" & F_ChangerAccent(txtEmailCliente.Text) & "|" & EmpresaIsenta & "||"

              Print #Number, "E03|" & F_OnlyNumbers(rstCliente!CNPJ) & "|"
        End If
        AxCidade = F_ChangerAccent(rstCliente!Cidade)
        If Not IsNull(rstCliente!Complemento) Then
             'Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodIBGE), rstCliente!CodigoIBGE, rstCliente!CodIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!CEP) & "|1058|BRASIL|1123392623|"
             If rstCliente!Cidade = "SAO PAULO" Or rstCliente!Cidade = "SÃO PAULO" Then
                    Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|3550308|SAO PAULO|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!cep) & "|1058|BRASIL|1123392623|"
             Else
                    Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "|" & F_ChangerAccent(rstCliente!Complemento) & "|" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodigoIBGE), "3118205", rstCliente!CodigoIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!cep) & "|1058|BRASIL|1123392623|"
             End If
        Else
             'Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodIBGE), rstCliente!CodigoIBGE, rstCliente!CodIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!CEP) & "|1058|BRASIL| |"
             If rstCliente!Cidade = "SAO PAULO" Or rstCliente!Cidade = "SÃO PAULO" Then
                  Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|3550308|SAO PAULO|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!cep) & "|1058|BRASIL| |"
             Else
                  'Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodigoIBGE), "3550308", rstCliente!CodigoIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!cep) & "|1058|BRASIL| |"
                  Print #Number, "E05|" & F_ChangerAccent(rstCliente!Endereco) & "|" & rstCliente!numero & "| |" & F_ChangerAccent(rstCliente!Bairro) & "|" & IIf(IsNull(rstCliente!CodigoIBGE), "3118205", rstCliente!CodigoIBGE) & "|" & F_ChangerAccent(rstCliente!Cidade) & "|" & rstCliente!Estado & "|" & F_OnlyNumbers(rstCliente!cep) & "|1058|BRASIL| |"
             End If
        End If
        
        Dim rstItensDaNota As New ADODB.Recordset
        Dim cmdItensDaNota As New ADODB.Command
        Dim contadorH As Integer
        Dim TotalProduto As Double
        Dim TotalCreditoICMS As Double
        
        Set cmdItensDaNota.ActiveConnection = CnnConexao
        cmdItensDaNota.CommandText = "SP_ReturnNotasFiscaisItens"
        Set rstItensDaNota = cmdItensDaNota.Execute(, IDNota, adCmdStoredProc)
        With rstItensDaNota
              If .RecordCount > 0 Then
                 .MoveFirst
                 contadorH = 1
                 Dim Quant As Double
                 Dim axQuant As String
                 Dim AxTotal As Double
                 Dim axCST As String
                 Dim axCEST As String
                 Dim TotalImpostosAproximados As Double
                 Dim ImpostoAproximado As Double
                 Do While Not .EOF
                    axCEST = "1007900"       ' IIf(IsNull(!CEST), "1007900", !CEST)
                    Quant = IIf(!quantidade = 0, 1, !quantidade)
                    axQuant = Format(Quant, cMaskCurrencyTree)
                    AxTotal = Quant * !Valor
                    If F_OnlyNumbers(!CFOP) = "5101" Or F_OnlyNumbers(!CFOP) = "5102" Or F_OnlyNumbers(!CFOP) = "5405" Or F_OnlyNumbers(!CFOP) = "6102" Or F_OnlyNumbers(!CFOP) = "5202" Or F_OnlyNumbers(!CFOP) = "6202" Or F_OnlyNumbers(!CFOP) = "5411" _
                       Or F_OnlyNumbers(!CFOP) = "5915" Or F_OnlyNumbers(!CFOP) = "6915" Or F_OnlyNumbers(!CFOP) = "6411" Or F_OnlyNumbers(!CFOP) = "1411" Then
                            If Len(Trim(txtCnpjCliente.Text)) >= 18 Then
                               If IE = "" Then
                                    axCST = "102"
                               Else
                                    axCST = "101"
                               End If
                            Else
                               axCST = "102"
                            End If
                            If ChkClienteIsento.Value Then axCST = "400"
                    End If
                    If F_OnlyNumbers(!CFOP) = "5405" Then
                        axCST = "500"
                    End If
                    If F_OnlyNumbers(!CFOP) = "1554" Or F_OnlyNumbers(!CFOP) = "2554" Or F_OnlyNumbers(!CFOP) = "5554" Or F_OnlyNumbers(!CFOP) = "6554" Or F_OnlyNumbers(!CFOP) = "5551" Or F_OnlyNumbers(!CFOP) = "1949" Or F_OnlyNumbers(!CFOP) = "2949" Or F_OnlyNumbers(!CFOP) = "5949" Or F_OnlyNumbers(!CFOP) = "6949" Then
                        axCST = "400"
                    End If
                    ImpostoAproximado = AxTotal * (!AliquotaIBPT / 100)
                    Print #Number, "H|" & Str(contadorH) & "| |"
                   'Print #Number, "I|" & !Codigo & "|SEM GTIN|" & F_ChangerAccent(!Descricao) & " Total aproximado de tributos federais, estaduais e  municipais: " & AjustaNum(ImpostoAproximado, 2) & "|" & F_OnlyNumbers(!NCM) & "||" & F_OnlyNumbers(!CFOP) & "|" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!quantidade, 3) & "|" & AjustaNum(!Valor, 4) & "|" & AjustaNum(AxTotal, 2) & "|SEM GTIN|" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!quantidade, 4) & "|" & AjustaNum(!Valor, 4) & "|0.00|0.00|" & AjustaNum(!Desconto, 4) & "|0.00|1||0|||||||"
                    Print #Number, "I|" & !Codigo & "|SEM GTIN|" & Left(F_ChangerAccent(!Descricao) & " Total de tributos federais, estaduais e municipais: " & AjustaNum(ImpostoAproximado, 2), 120) & "|" & F_OnlyNumbers(!NCM) & "|" & F_OnlyNumbers(axCST) & "|" & F_OnlyNumbers(!CFOP) & "|" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!quantidade, 3) & "|" & AjustaNum(!Valor, 4) & "|" & AjustaNum(AxTotal, 2) & "|SEM GTIN|" & F_ChangerAccent(!Unidade) & "|" & AjustaNum(!quantidade, 4) & "|" & AjustaNum(!Valor, 4) & "|0.00|0.00|" & AjustaNum(!Desconto, 4) & "|" & AjustaNum(txtTotalOutrasDespesas.Text, 2) & "|1||0|||" & axCEST & "||||"
                    Print #Number, "M|"
                    Print #Number, "N|"
                    'liberar este linha se eles pagarem ICMS
'                    If !ICMS > 0 Then
'                        vBC = !Quantidade * !Unitario
'                        vIcms = vBC * (!ICMS / 100)
'                        Print #Number, "N02|0|" & !CST & "|3|" & AjustaNum(vBC, 2) & "|" & AjustaNum(!ICMS, 2) & "|" & AjustaNum(vIcms, 2) & "|"
'                    Else
                        If RegimeTributario = "3" Then
                            Print #Number, "N06|0|41|"
                        Else
                                If axCST = "101" Then
                                    Print #Number, "N10c|0|" & axCST & "|" & AjustaNum(axCreditoICMS, 2) & "|" & AjustaNum(AxTotal * (axCreditoICMS / 100), 2) & "|"
                                End If
                                If axCST = "400" Or axCST = "102" Then
                                   Print #Number, "N10d|0|" & axCST & "|"
                                End If
                                If axCST = "500" Then
                                   Print #Number, "N10g|0|500||||"
                                End If
                        End If
                        TotalCreditoICMS = TotalCreditoICMS + AxTotal * (axCreditoICMS / 100)
                    'End If
                    
                    Print #Number, "O| | | | |999|"
                    Print #Number, "O08|53|"
                    Print #Number, "Q|"
                    Print #Number, "Q04|09|"
        
                    Print #Number, "S|"
                    Print #Number, "S04|09|"
                    TotalProduto = TotalProduto + AxTotal
                    
                    contadorH = contadorH + 1
                    TotalImpostosAproximados = TotalImpostosAproximados + ImpostoAproximado
                    .MoveNext
                 Loop
              End If
        End With
        
        Print #Number, "W|"
        Print #Number, "W02|" & AjustaNum(txtBaseCalculoIcms.Text, 2) & "|" & AjustaNum(txtTotalIcms.Text, 2) & "|0.00|0.00|" & AjustaNum(TotalProduto, 2) & "|" & AjustaNum(txtTotalFrete.Text, 2) & "|" & AjustaNum(txtTotalSeguro.Text, 2) & "|" & AjustaNum(txtTotalDesconto.Text, 2) & "|0.00|0.00|0.00|0.00|" & AjustaNum(txtTotalOutrasDespesas.Text, 2) & "|" & AjustaNum((TotalProduto + TotalIPI + txtTotalFrete.Text + txtTotalSeguro.Text + txtTotalOutrasDespesas.Text - txtTotalDesconto.Text), 2) & "|0.00|0.00|0.00|0.00|0.00|0.00|0.00|0.00|0.00|"
        Print #Number, "W23|0.00|0.00|0.00|0.00|0.00|0.00|0.00|"
        Print #Number, "X|" & Left(CboTipoOperacao.Text, 1) & "|"
        
        Dim rstTransportadora As New ADODB.Recordset
        Dim cmdTransportadora As New ADODB.Command
        Set cmdTransportadora.ActiveConnection = CnnConexao
            cmdTransportadora.CommandText = "SP_ReturnCadastroTransportadoras"
        Set rstTransportadora = cmdTransportadora.Execute(, cboTransportadora.id, adCmdStoredProc)
        With rstTransportadora
              If .RecordCount > 0 Then
                 .MoveFirst
                 'Print #Number, "X03|" & F_ChangerAccent(!Nome) & "| | | | | | |"
                   If rstTransportadora!Nome = "O PROPRIO" Or rstTransportadora!Nome = "NOSSO CARRO" Then
                       Print #Number, "X03|" + Trim(F_ChangerAccent(rstTransportadora!Nome)) & "| | | | | | |"
                   Else
                   
                       Print #Number, "X03|" + Trim(F_ChangerAccent(rstTransportadora!Nome)) & "| |" & Trim(IIf(IsNull(rstTransportadora!Endereco), Null, F_ChangerAccent(rstTransportadora!Endereco))) & "|" & IIf(IsNull(rstTransportadora!Cidade), Null, Trim(F_ChangerAccent(rstTransportadora!Cidade))) & "|SP|"
                                      ' X03|xNome                                                |IE|                                                                                                         xEnder|xMun|UF|
                   End If
                   If Len(Trim(rstTransportadora!CNPJ)) >= 14 Then
                          Print #Number, "X04|" + Trim(F_OnlyNumbers(rstTransportadora!CNPJ)) + "| | | | | | |"
                    Else
                          'If rstTransportadora!CNPJ = Null Or Trim(F_ChangerAccent(rstTransportadora!Nome)) = "O PROPRIO" Then
                              Print #Number, "X05| | | | | | | |"
                          'Else
                          '    Print #Number, "X05|" + IIf(IsNull(rstTransportadora!CNPJ), Null, Trim(F_OnlyNumbers(rstTransportadora!CNPJ))) + "| | | | | | |"
                          'End If
                    End If
             End If
        End With
        If txtPlacaVeiculo.Text <> vbNullString Then
           Print #Number, "X18|" & txtPlacaVeiculo.Text & "|SP|"
        End If
        Print #Number, "X26|" & txtQuantidadeVolumes.Text & "|" & txtEspecie.Text & "|" & txtMarca.Text & "| |" & AjustaNum(txtPesoBruto.Text, 3) & "|" & AjustaNum(txtPesoLiquido.Text, 3) & "|"
        If txtParcelaDuplicata1.Text <> "" And ActVencimentoDuplicata1.Text <> "" And txtValorDuplicata1.Text <> "" Then
                Print #Number, "Y|"
                Print #Number, "Y02|" & txtNumeroFatura.Text & "|" & AjustaNum(txtValorOriginalFatura.Text, 2) & "|" & AjustaNum(txtValorDescontoFatura.Text, 2) & "|" & AjustaNum(txtValorLiquidoFatura.Text, 2) & "|"
                Print #Number, "Y07|" & F_Zero(txtParcelaDuplicata1.Text, 3) & "|" & Format(ActVencimentoDuplicata1.Text, "YYYY-MM-DD") & "|" & AjustaNum(txtValorDuplicata1.Text, 2) & "|"
        End If
        If txtParcelaDuplicata2.Text <> "" And ActVencimentoDuplicata2.Text <> "" And txtValorDuplicata2.Text <> "" Then
               Print #Number, "Y07|" & F_Zero(txtParcelaDuplicata2.Text, 3) & "|" & Format(ActVencimentoDuplicata2.Text, "YYYY-MM-DD") & "|" & AjustaNum(txtValorDuplicata2.Text, 2) & "|"
        End If
        If txtParcelaDuplicata3.Text <> "" And ActVencimentoDuplicata3.Text <> "" And txtValorDuplicata3.Text <> "" Then
               Print #Number, "Y07|" & F_Zero(txtParcelaDuplicata3.Text, 3) & "|" & Format(ActVencimentoDuplicata3.Text, "YYYY-MM-DD") & "|" & AjustaNum(txtValorDuplicata3.Text, 2) & "|"
        End If
         If txtParcelaDuplicata4.Text <> "" And ActVencimentoDuplicata4.Text <> "" And txtValorDuplicata4.Text <> "" Then
               Print #Number, "Y07|" & F_Zero(txtParcelaDuplicata4.Text, 3) & "|" & Format(ActVencimentoDuplicata4.Text, "YYYY-MM-DD") & "|" & AjustaNum(txtValorDuplicata4.Text, 2) & "|"
        End If

        Print #Number, "YA|0.00|"
        Print #Number, "YA01||" & IIf(InStr(CboNaturezaOperacao.Text, "Devolução") = 1, "90", "15") & "|" & IIf(InStr(CboNaturezaOperacao.Text, "Devolução") = 1, "0.00", AjustaNum(txtTotalNota.Text, 2)) & "|"
        
        'Duplicatas
'        Dim rstDuplicatas As New ADODB.Recordset
'        Dim cmdDuplicatas As New ADODB.Command
'        Set cmdDuplicatas.ActiveConnection = CnnConexao
'            cmdDuplicatas.CommandText = "SP_ReturnCadastroTransportadoras"
'        Set rstDuplicatas = cmdDuplicatas.Execute(, 0, adCmdStoredProc)
'        With rstDuplicatas
'              If .RecordCount > 0 Then
'                 .MoveFirst
'                 Print #Number, "Y|"
'                 Do While Not .EOF
'                          Print #Number, "Y07|" & TxtNumeroNFe.Text & !Letra & "|" & Format(!Vencimento, "YYYY-MM-DD") & "|" & AjustaNum(!Valor, 2) & "|"
'                          vObs = "VENCIMENTOS : " & TxtNumeroNFe.Text & !Letra & "  " & !Vencimento & " R$ " & AjustaNum(!Valor, 2) & " "
'                          .MoveNext
'                 Loop
'              End If
'        End With
        'If txtBaseCalculoIcms.Text = 0 Then
            'Print #Number, "Z||Mercadorias Isentas conforme Art. 2 Inciso do Decreto 53,.480 de 25.09.08 e artigo 140, do Anexo I, do oDecreto 45490/00 do RICMS Sao Paulo"
           'Print #Number, "Z||DOCUMENTO EMITIDO POR EMPRESA ME OU EPP. OPTANTE PELO SIMPLES NACIONAL NAO GERA DIREITO A CREDITO FISCAL DE IPI " & vObs
            TextoCredito = ""
            If axCST = "101" Then
               TextoCredito = "EMITENTE OPTANTE PELO SIMPLES NACIONAL PERMITE APROVEITAMENTO DE CREDITO DE ICMS ALÍQUOTA DE " & AjustaNum(axCreditoICMS, 2) & " % NO VALOR DE R$ " & AjustaNum(TotalCreditoICMS, 2) & " NOS TERMOS DO ART. 23 DA LC 123/2006. NÃO GERA CRÉDITO FISCAL DE IPI "
            End If
            txtInformacoesComplementaresContribuinte.Text = Replace(txtInformacoesComplementaresContribuinte.Text, vbCrLf, " - ")
            If InStr(CboNaturezaOperacao.Text, "Devolução") = 1 Or EmpresaCNPJ = "01.899.261/0001-58" Then
                  Print #Number, "Z||"; F_ChangerAccent(DadosAdicionaisNota) & " " & TextoCredito & F_ChangerAccent(txtInformacoesComplementaresContribuinte.Text)
            Else
                  Print #Number, "Z||"; TextoCredito & "  - " & F_ChangerAccent(txtInformacoesComplementaresContribuinte.Text)
            End If
       'End If
        Close #Number
        
        SGerarNota_A1
        
        Exit Sub
        
        
        
SArquivoERRO:
       MsgBox "Erro ao criar o arquivo para Nota Fiscal Eletronica. Há dados inconsistentes para criar a Nota.", vbInformation
       FlagStatus = False
       S_EndOFMessage
End Sub
Private Function FRetornoNFe(Nfe As String, Cancelamento As Boolean)
        On Error GoTo errorRetornoNfe
        SSTabNotasFiscais.Tab = 7

        Dim ResultadoRetorno As String
        MSGAlerta.titulo = "Retorno NFe"
        MSGAlerta.Mensagem = "Consultando Nota Fiscal Eletrônica. Por favor, aguarde..."
        MSGAlerta.Show
        DoEvents
        Sleep (15000)
       
        Dim Dados() As String
        Dim arq As String
        Dim n As Long
        Dim conteudo As String
        Dim linhas() As String
        Dim penúltima As Integer
        Dim penultima As String
        Dim Ultimos10caracteres As String
        Dim Msg As String
        Dim Contador As Integer
        
     Unload MSGAlerta
     Do While Contador <= 3
        Nfe = F_Zero(Nfe, 5)
        ResultadoRetorno = Dir$(CaminhoNFeRetorno & "NF" & Nfe & ".txt")
        If ResultadoRetorno <> "" Then
        
                    arq = CaminhoNFeRetorno & "NF" & Nfe & ".txt"
                    
                    n = FreeFile()
                    Open arq For Input As #n
                        conteudo = Input(LOF(n), n)
                    Close #n
                    linhas = Split(conteudo, vbCrLf)
                    penultima = linhas(UBound(linhas) - 1)
                    Dados = Split(penultima, "|")
                    If Left(penultima, 3) = "MSG" Then
                       LblStatus.Caption = F_ChangerAccent(Dados(1))
                       FlagStatus = False
                    Else
                            If Cancelamento Then
                                    If Dados(2) = "135" Then
                                        FlagCancelada = True
                                        LblStatus.Caption = "NOTA FISCAL CANCELADA"
                                        LblProtocolo.Caption = vbNullString
                                        LblChave.Caption = vbNullString
                                        ProtocoloCancelada = Dados(1)
                                        RespostaCancelada = Dados(3)
                                        ChaveNFeCancelada = Dados(4)
                                        ChaveEventoCancelada = Dados(5)
                                        DataEventoCancelada = Dados(6)
                                    Else
                                        FlagCancelada = False
                                        LblProtocolo.Caption = vbNullString
                                        LblChave.Caption = vbNullString
                                        FlagCancelada = False
                                        
                                    End If
                            
                            
                            Else
                                    LblStatus.Caption = F_ChangerAccent(Dados(4))
                                    LblProtocolo.Caption = Dados(1)
                                    LblChave.Caption = Dados(5)
                                    If Left(LblStatus.Caption, 10) = "Autorizado" Then
                                       FlagStatus = True
                                    Else
                                       LblProtocolo.Caption = vbNullString
                                       LblChave.Caption = vbNullString
                                       FlagStatus = False
                                    End If
                           End If
                    End If
                    Exit Do
        Else
                   
                   S_ErroBox "Arquivo de retorno não encontrado.", _
                            " Verificar Novamente. ", _
                             "Validação de dados."
                  Contador = Contador + 1
        End If
    Loop
errorRetornoNfe:
       S_EndOFMessage
End Function
Private Function FRetornaAliquotaIBPT(argNCM As String)
        If Trim(argNCM) <> vbNullString Then
                Dim rstNCM As New ADODB.Recordset
                Dim cmdNCM As New ADODB.Command
                Dim AliquotaIBPT As Double
                
                Set cmdNCM.ActiveConnection = CnnConexao
                    cmdNCM.CommandText = "SP_ReturnNCM"
                Set rstNCM = cmdNCM.Execute(, argNCM, adCmdStoredProc)
                AliquotaIBPT = 0
                With rstNCM
                     If .RecordCount > 0 Then
                        AliquotaIBPT = !NacionalFederal + !Importadosfederal + !Estadual + !Municipal
                     End If
                End With
         End If
         FRetornaAliquotaIBPT = AliquotaIBPT


End Function
Private Function FcNF()
        On Error GoTo errorFcNF

        FcNF = F_OnlyNumbers(Left(actDataEmissao.Text, 5)) & F_Zero(CStr(IDNota), 5)
        
        Exit Function
        
errorFcNF:


End Function
Private Function CriaChaveNFe(UF As String, ano As String, Mes As String, CNPJ As String, modelo As String, serie As String, numero As String, TPEmis As String, CodigoSeguranca As String)
      
      Dim DigitoVerificador As String
      Dim Resultado As String
      
      Resultado = UF & ano & Mes & CNPJ & modelo & serie & numero & TPEmis & CodigoSeguranca
      
      DigitoVerificador = FCalculaModulo11(Resultado)
      
      Resultado = Resultado & DigitoVerificador
      
      CriaChaveNFe = Resultado
End Function

Public Function FCalculaModulo11(ByVal num As String) As String
    Dim comprimento, i, algarismo
    Dim Soma, multiplicador As Long
    Dim Resto As String
    
    On Error GoTo errFCalculaModulo11

    comprimento = Len(num)
    multiplicador = 9
    
    For i = comprimento To 1 Step -1
        algarismo = CInt(Mid(num, i, 1))
        Soma = Soma + algarismo * multiplicador
        multiplicador = IIf(multiplicador = 2, 9, multiplicador - 1)
    Next
    Resto = Soma Mod 11
    FCalculaModulo11 = Trim(IIf(Resto = 10, "X", Str(Resto)))
    Exit Function
    
errFCalculaModulo11:
        FCalculaModulo11 = "0"
End Function

Private Sub SDadosContrato()
On Error GoTo ErroDadosContrato

        If txtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato e do sub contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         SCombos
         SToNewContrato
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosContrato As New ADODB.Recordset
         Dim cmdDadosContrato As New ADODB.Command
         
         Set cmdDadosContrato.ActiveConnection = CnnConexao
             cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
         Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
         With rstDadosContrato
                If .RecordCount > 0 Then
                
                    'vrtIDOrcamento = IIf(IsNull(!ID_Orcamento), vbNullString, !ID_Orcamento)
                    txtSubContrato.Text = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                    IDCliente = !ID_Cliente
                    IDObra = !ID_Obra
                    txtCnpjCliente = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                    txtRazaoSocialCliente = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                    txtInscricaoEstadualCliente = IIf(IsNull(!InscricaoEstadual), vbNullString, !InscricaoEstadual)
                    txtInscricaoSuframaCliente = vbNullString
                    txtEmailCliente.Text = IIf(IsNull(!email), vbNullString, !email)
                    txtLogradouroCliente.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtNumeroCliente.Text = IIf(IsNull(!numero), vbNullString, !numero)
                    txtComplementoCliente.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    MaskCepCliente.Text = IIf(IsNull(!cep), vbNullString, Left(!cep, 5) & "-" & Right(!cep, 3))
                    txtTelefoneCliente.Text = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                    txtCidadeCliente.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstadoCliente.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtPaisCliente.Text = "BRASIL"
                End If
         End With
         S_EndOFMessage
         Exit Sub
         
ErroDadosContrato:
         S_ErroBox "Falta de informação ao carregar dados do contrato", "Verifique dados do contrato", "Consistencia de Dados"
End Sub

Private Sub SDadosPedidosVenda()
       
         SCombos
         SToNewContrato
         
         Rem *** CARREGANDO DADOS DO CONTRATO ***
         Dim rstDadosPedidosVenda As New ADODB.Recordset
         Dim cmdDadosPedidosVenda As New ADODB.Command
         
         Set cmdDadosPedidosVenda.ActiveConnection = CnnConexao
             cmdDadosPedidosVenda.CommandText = "SPVendas_ReturnDadosPedidoVenda"
         Set rstDadosPedidosVenda = cmdDadosPedidosVenda.Execute(, txtPedidoVenda.Text, adCmdStoredProc)
         With rstDadosPedidosVenda
                If .RecordCount > 0 Then
                
                    IDCliente = !ID_Cliente
                    IDObra = !ID_Obra
                    txtCnpjCliente = IIf(IsNull(!CNPJ), vbNullString, !CNPJ)
                    txtRazaoSocialCliente = IIf(IsNull(!Nome), vbNullString, !Nome)
                    txtInscricaoEstadualCliente = IIf(IsNull(!InscricaoEstadual), vbNullString, !InscricaoEstadual)
                    txtInscricaoSuframaCliente = vbNullString
                    txtEmailCliente.Text = IIf(IsNull(!email), vbNullString, !email)
                    txtLogradouroCliente.Text = IIf(IsNull(!Endereco), vbNullString, !Endereco)
                    txtNumeroCliente.Text = IIf(IsNull(!numero), vbNullString, !numero)
                    txtComplementoCliente.Text = IIf(IsNull(!Complemento), vbNullString, !Complemento)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    txtBairroCliente.Text = IIf(IsNull(!Bairro), vbNullString, !Bairro)
                    MaskCepCliente.Text = IIf(IsNull(!cep), vbNullString, !cep)
                    txtTelefoneCliente.Text = IIf(IsNull(!Telefone), vbNullString, !Telefone)
                    txtCidadeCliente.Text = IIf(IsNull(!Cidade), vbNullString, !Cidade)
                    txtEstadoCliente.Text = IIf(IsNull(!Estado), vbNullString, !Estado)
                    txtPaisCliente.Text = "BRASIL"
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
         
         STitleProdutos
         
         Rem *** CARREGANDO EQUIPAMENTOS DO CONTRATO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
            'cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContratoParaNota"
         Set rstEquipamentos = cmdEquipamentos.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                 STitleProdutos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = IIf(CboTipoOperacao.Text = "1 - Saida", "5.949", "1.949")
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), 0, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = IIf(IsNull(!Preco), 0, Format(!Preco, cMaskCurrency))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!TotalVenda), 0, !TotalVenda), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            Else
                                    S_ErroBox "O Equipamento " & !Codigo & " - " & !Descricao & " não tem NCM informado.", _
                                             "Atualize o cadastro do Equipamento.", _
                                             "Consistência de Dados"
                                    Exit Sub
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim CmdAcessorios As New ADODB.Command
         
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContratoParaNota"
         Set rstAcessorios = CmdAcessorios.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = IIf(CboTipoOperacao.Text = "1 - Saida", "5.554", "1.554")
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), vbNullString, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         SCalculoNota
End Sub

Private Sub SEquipamentosPedidoVenda()
 
         Rem *** CARREGANDO EQUIPAMENTOS DO CONTRATO ***
         Dim rstEquipamentosPedidoVenda As New ADODB.Recordset
         Dim cmdEquipamentosPedidoVenda As New ADODB.Command
         
         Set cmdEquipamentosPedidoVenda.ActiveConnection = CnnConexao
             cmdEquipamentosPedidoVenda.CommandText = "SPVendas_ReturnEquipamentosPedidoVendaParaNota"
         Set rstEquipamentosPedidoVenda = cmdEquipamentosPedidoVenda.Execute(, txtPedidoVenda.Text, adCmdStoredProc)
         With rstEquipamentosPedidoVenda
                 STitleProdutos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = "5.554"
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), 0, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentosPedidoVenda = Nothing
                Set cmdEquipamentosPedidoVenda = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessoriosPedidoVenda As New ADODB.Recordset
         Dim cmdAcessoriosPedidoVenda As New ADODB.Command
         
         Set cmdAcessoriosPedidoVenda.ActiveConnection = CnnConexao
             cmdAcessoriosPedidoVenda.CommandText = "SPVendas_ReturnAcessoriosPedidoVendaParaNota"
         Set rstAcessoriosPedidoVenda = cmdAcessoriosPedidoVenda.Execute(, txtPedidoVenda.Text, adCmdStoredProc)
         With rstAcessoriosPedidoVenda
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = "5.554"
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), vbNullString, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstAcessoriosPedidoVenda = Nothing
                Set cmdAcessoriosPedidoVenda = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         SCalculoNota
End Sub


Private Sub SEquipamentosContratoEncerrado()
         'No encerramento tem q trazer todos os equipamentos desde o primeiro contrato
 
         If txtContrato.Text = vbNullString Then
            S_ErroBox "Informe o numero do contrato.", _
                      "Informe os campos obrigatorios.", _
                      "Consistência de Dados"
            Exit Sub
         End If
         
         STitleProdutos
         
         Rem *** CARREGANDO EQUIPAMENTOS DO CONTRATO ***
         Dim rstEquipamentos As New ADODB.Recordset
         Dim cmdEquipamentos As New ADODB.Command
         
         Set cmdEquipamentos.ActiveConnection = CnnConexao
            'cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContrato"
             cmdEquipamentos.CommandText = "SPVendas_ReturnEquipamentosContratoParaNota"
         Set rstEquipamentos = cmdEquipamentos.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstEquipamentos
                 STitleProdutos
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Equipamento) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Equipamento
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!UnidadeMedida), vbNullString, !UnidadeMedida)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = IIf(CboTipoOperacao.Text = "1 - Saida", "5.554", "1.554")
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), 0, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Preco), 0, !Preco), cMaskCurrency)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!TotalVenda), 0, !TotalVenda), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         Rem *** CARREGANDO ACESSÓRIOS DO CONTRATO ***
         Dim rstAcessorios As New ADODB.Recordset
         Dim CmdAcessorios As New ADODB.Command
         
         Set CmdAcessorios.ActiveConnection = CnnConexao
             CmdAcessorios.CommandText = "SPVendas_ReturnAcessoriosContratoParaNota"
         Set rstAcessorios = CmdAcessorios.Execute(, txtContrato.Text & "/" & txtSubContrato.Text, adCmdStoredProc)
         With rstAcessorios
                If .RecordCount > 0 Then
                   .MoveLast: .MoveFirst
                   Do While Not .EOF
                            If Not IsNull(!ID_Acessorio) And Not IsNull(!NCM) Then
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 0) = !ID_Acessorio
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 2) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 3) = IIf(IsNull(!Unidade), vbNullString, !Unidade)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 4) = IIf(CboTipoOperacao.Text = "1 - Saida", "5.554", "1.554")
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 5) = IIf(IsNull(!NCM), vbNullString, !NCM)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 6) = IIf(IsNull(!quantidade), 0, Format(!quantidade, cMaskCurrencyTree))
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 7) = Format(IIf(IsNull(!Valor), 0, !Valor), cMaskCurrency)
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 8) = 0
                                    MSHFlexGridProdutos.TextMatrix(MSHFlexGridProdutos.Rows - 1, 9) = Format(IIf(IsNull(!Total), 0, !Total), cMaskCurrency)
                                    MSHFlexGridProdutos.AddItem vbNullString
                            End If
                            .MoveNext
                   Loop
                End If
                .Close
                Set rstEquipamentos = Nothing
                Set cmdEquipamentos = Nothing
         End With
         S_FlexColor RGB(193, 223, 239), RGB(255, 255, 255), MSHFlexGridProdutos

         SCalculoNota
End Sub



Private Sub txtUnidadeComercial_GotFocus()
        With txtUnidadeComercial
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtUnidadeComercial_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNCM.SetFocus
End Sub

Private Sub txtUnidadeComercial_LostFocus()
        txtUnidadeComercial.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDescontoFatura_GotFocus()
        With txtValorDescontoFatura
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDescontoFatura_KeyPress(KeyAscii As Integer)

         If KeyAscii = vbKeyReturn Then
            If txtValorDescontoFatura.Text = "" Then txtValorDescontoFatura.Text = 0
            txtValorDescontoFatura.Text = Format(txtValorDescontoFatura.Text, cMaskCurrency)
            If txtValorOriginalFatura.Text <> "" And txtValorDescontoFatura.Text <> "" Then
               txtValorLiquidoFatura.Text = Format(CDbl(txtValorOriginalFatura.Text) - CDbl(txtValorDescontoFatura.Text), cMaskCurrency)
            End If
            txtValorLiquidoFatura.SetFocus
         End If
End Sub

Private Sub txtValorDescontoFatura_LostFocus()
         txtValorDescontoFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDescontoProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtValorDescontoProduto.Text = vbNullString Then txtValorDescontoProduto.Text = 0
            SCalculaTotalProduto
            mcroundbuttonMenu(7).SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtValorDescontoProduto_LostFocus()
        txtValorDescontoProduto.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDuplicata1_GotFocus()
        With txtValorDuplicata1
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDuplicata1_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorDuplicata1.Text <> "" Then txtValorDuplicata1.Text = Format(txtValorDuplicata1, cMaskCurrency)
             txtParcelaDuplicata2.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
        End If
End Sub

Private Sub txtValorDuplicata1_LostFocus()
        txtValorDuplicata1.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDuplicata2_GotFocus()
        With txtValorDuplicata2
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDuplicata2_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtValorDuplicata2.Text <> "" Then txtValorDuplicata2.Text = Format(txtValorDuplicata2, cMaskCurrency)
             txtParcelaDuplicata3.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
          End If
End Sub

Private Sub txtValorDuplicata2_LostFocus()
        txtValorDuplicata2.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDuplicata3_GotFocus()
        With txtValorDuplicata3
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDuplicata3_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorDuplicata3.Text <> "" Then txtValorDuplicata3.Text = Format(txtValorDuplicata3, cMaskCurrency)
             txtParcelaDuplicata4.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
          End If
End Sub

Private Sub txtValorDuplicata3_LostFocus()
        txtValorDuplicata3.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorDuplicata4_GotFocus()
        With txtValorDuplicata4
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorDuplicata4_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
             If txtValorDuplicata4.Text <> "" Then txtValorDuplicata4.Text = Format(txtValorDuplicata4, cMaskCurrency)
             SSTabNotasFiscais.Tab = 6
             txtInformacoesComplementaresContribuinte.SetFocus
          ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
             KeyAscii = 0
          End If
End Sub

Private Sub txtValorDuplicata4_LostFocus()
        txtValorDuplicata4.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorLiquidoFatura_GotFocus()
        With txtValorLiquidoFatura
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorLiquidoFatura_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then
             If txtValorLiquidoFatura.Text = "" Then txtValorLiquidoFatura.Text = 0
             txtValorLiquidoFatura.Text = Format(txtValorLiquidoFatura.Text, cMaskCurrency)
             txtValorLiquidoFatura.SetFocus
          End If
End Sub

Private Sub txtValorLiquidoFatura_LostFocus()
        txtValorLiquidoFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorOriginalFatura_GotFocus()
         With txtValorOriginalFatura
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorOriginalFatura_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtValorOriginalFatura.Text = "" Then txtValorOriginalFatura.Text = 0
           txtValorOriginalFatura.Text = Format(txtValorOriginalFatura.Text, cMaskCurrency)
           SCalculaTotalProduto
           txtValorDescontoFatura.SetFocus
        End If
End Sub

Private Sub txtValorOriginalFatura_LostFocus()
        txtValorOriginalFatura.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorUnitarioProduto_GotFocus()
        With txtValorUnitarioProduto
            .SelLength = Len(.Text)
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorUnitarioProduto_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtValorUnitarioProduto.Text = vbNullString Then txtValorUnitarioProduto.Text = 1
            SCalculaTotalProduto
            txtValorDescontoProduto.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 43 Or KeyAscii > 57 Then
              KeyAscii = 0
        End If
End Sub

Private Sub txtValorUnitarioProduto_LostFocus()
        txtValorUnitarioProduto.BackColor = IniColorLostFocus
End Sub

Private Sub SGerarNota_A1()
     S_Message "Gerando Nota Fiscal - SGerarNota_A1..."
     
    On Error GoTo SAI
  
    
    Dim Retorno As String
    Dim token As String
    Dim conteudo As String
    
    Let conteudo = fLerRetornoTXT_A1(CaminhoNFe & "NF" & TxtNumeroNFe.Text & ".txt")
    If (CaminhoNFe <> "") And (conteudo <> "") And (Ambiente <> "") Then
        'Faz a emissão síncrona
        Retorno = emitirNFeSincrono(conteudo, "txt", F_OnlyNumbers(rstEmpresa!CNPJ), "XP", Ambiente, CaminhoNFe, True)
               
        'Abaixo, confira um exemplo de tratamento de retorno da função emitirNFeSincrono
        Dim statusEnvio, statusConsulta, statusDownload, cStat, chNFe, nProt, Motivo, nsNRec, erros As String
        
        'Lê o statusEnvio
        S_Message "Gerando Nota Fiscal - statusEnvio..."
        statusEnvio = LerDadosJSON(Retorno, "statusEnvio", "", "")
        'Lê o statusConsulta
        S_Message "Gerando Nota Fiscal - statusConsulta..."
        statusConsulta = LerDadosJSON(Retorno, "statusConsulta", "", "")
        'Lê o statusDownload
        S_Message "Gerando Nota Fiscal - statusDownload..."
        statusDownload = LerDadosJSON(Retorno, "statusDownload", "", "")
        'Lê o cStat
        S_Message "Gerando Nota Fiscal - cStat..."
        cStat = LerDadosJSON(Retorno, "cStat", "", "")
        'Lê a chNFe
        S_Message "Gerando Nota Fiscal - cStat chNFe..."
        cStat = LerDadosJSON(Retorno, "chNFe", "", "")
        'Lê o nProt
        S_Message "Gerando Nota Fiscal - nProt..."
        nProt = LerDadosJSON(Retorno, "nProt", "", "")
        'Lê o motivo
        S_Message "Gerando Nota Fiscal - motivo..."
        Motivo = LerDadosJSON(Retorno, "motivo", "", "")
        'Lê o nsNRec
        S_Message "Gerando Nota Fiscal - nsNRec..."
        nsNRec = LerDadosJSON(Retorno, "nsNRec", "", "")
        'Lê os erros
         S_Message "Gerando Nota Fiscal - erros..."
        erros = LerDadosJSON(Retorno, "erros", "", "")
        
        'Agora que você já leu os dados, é aconselhável que faça o salvamento de todos
        'eles no seu banco de dados antes de prosseguir para o teste abaixo
                 
        'Testa se houve sucesso na emissão
        S_Message "Gerando Nota Fiscal - statusEnvio = 200..."
        If (statusEnvio = 200) Or (statusEnvio = -6) Then
            'Testa se houve sucesso na consulta
            If (statusConsulta = 200) Then
                'Testa se a nota foi autorizada
                If (cStat = 100) Then
                    'Aqui dentro você pode realizar procedimentos como desabilitar o botão de emitir, etc
                    MsgBox (Motivo)
                     FlagStatus = True
                    'Testa se o download teve problemas
                    If (statusDownload <> 200) Then
                        MsgBox (Motivo)
                    End If
                Else
                    'Aqui você pode mostrar alguma solução para o parceiro ou exibir opção de editar a nota
                    MsgBox (Motivo)
                    FlagStatus = True
                End If
            'Caso tenha dado erro na consulta
            Else
                'Aqui você pode mostrar uma mensagem ao usuário
                MsgBox (Motivo + Chr(13) + erros)
            End If
        Else
            'Aqui você pode exibir para o usuário o erro que ocorreu no envio
            S_Message "Gerando Nota Fiscal -    ERRO..."
            MsgBox (Motivo + Chr(13) + erros)
            FlagStatus = False
        End If
    Else
        MsgBox ("Todos os campos devem ser preenchidos")
        FlagStatus = False
    End If
    
    Exit Sub
SAI:
    MsgBox ("Problemas ao Requisitar emissão ao servidor" & vbNewLine & Err.Description), vbInformation, "Erro ao Gerar Nfe"
    FlagStatus = False
End Sub

Private Function fLerRetornoTXT_A1(caminho As String) As String
        Dim retornoTxt As String
        Dim F As Long, Linha As String
        
On Error GoTo ErrorLerRetornoTXT

        If caminho = vbNullString Then
           fLerRetornoTXT_A1 = vbNullString
           Exit Function
        End If
        
        F = FreeFile
        Open caminho For Input As F   'abre o arquivo texto
        Do While Not EOF(F)
                 Line Input #F, Linha 'lê uma linha do arquivo texto
                 retornoTxt = retornoTxt + Linha + Chr(13)
        Loop
        Close #F
        
        fLerRetornoTXT_A1 = retornoTxt
        Exit Function
        
ErrorLerRetornoTXT:
       S_ErroBox "Erro ao carregar arquivo da Nota Fiscal", "Verifique se o arquivo txt foi criado", "Consistencia de Dados"

End Function

Private Sub SConfigurarAmbiente()
        On Error GoTo ErrorAmbiente
                  Let SqlView = "Select * From Vendas_ConfiguracaoFaturamento " & _
                                "Where Vendas_ConfiguracaoFaturamento.FlagExclusao=False"
                  
                  Set rstView = CreateObject("ADODB.RecordSet")
                  Set rstView.ActiveConnection = CnnConexao
                      rstView.Open SqlView, , adOpenKeyset, adCmdTable
                  With rstView
                         Ambiente = Trim(!ID_Ambiente)
                         HorarioDeVerao = False
                         UltimaNotaEmitida = IIf(IsNull(!UltimaNota), 0, !UltimaNota)
                         DadosAdicionaisNota = IIf(IsNull(!DadosAdicionaisNota), Null, !DadosAdicionaisNota)
                  End With
                  rstView.Close
                  Set rstView = Nothing
                  Exit Sub
ErrorAmbiente:
                 S_ErroBox "Falta informação no Painel de Configuração", "Entre em contato com o Suporte", "Consistencia de Dados"
            
End Sub
