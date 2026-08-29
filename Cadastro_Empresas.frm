VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Cadastro_Empresas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Empresas"
   ClientHeight    =   8190
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   15375
   ForeColor       =   &H00808000&
   Icon            =   "Cadastro_Empresas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8190
   ScaleWidth      =   15375
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6255
      Left            =   13680
      ScaleHeight     =   6255
      ScaleWidth      =   1815
      TabIndex        =   39
      Top             =   1200
      Width           =   1815
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   7
         Left            =   0
         TabIndex        =   40
         ToolTipText     =   "Gravar ou Alterar uma Empresa"
         Top             =   0
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1508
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
         Picture         =   "Cadastro_Empresas.frx":0C9A
         BackColor       =   16761024
         ForeColor       =   15202555
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   855
         Index           =   9
         Left            =   0
         TabIndex        =   41
         ToolTipText     =   "Sair do cadastro de Empresas"
         Top             =   1080
         Width           =   1695
         _ExtentX        =   2990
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
         Picture         =   "Cadastro_Empresas.frx":0E8F
         BackColor       =   16761024
      End
   End
   Begin VB.Frame FrameEmpresas 
      Caption         =   "Empresa"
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
      Height          =   6495
      Index           =   0
      Left            =   120
      TabIndex        =   15
      Top             =   1080
      Width           =   13455
      Begin VB.CommandButton butCep 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   2880
         Picture         =   "Cadastro_Empresas.frx":1083
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   1440
         Width           =   375
      End
      Begin VB.TextBox txtTelefone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   80
         TabIndex        =   37
         Top             =   3600
         Width           =   6495
      End
      Begin VB.TextBox txtSite 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   35
         Top             =   4320
         Width           =   6495
      End
      Begin VB.TextBox TxtEmailEmpresa 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   33
         Top             =   3960
         Width           =   6495
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   5
         Top             =   1800
         Width           =   6495
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   2
         Top             =   720
         Width           =   8295
      End
      Begin VB.TextBox txtCnpj 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   20
         TabIndex        =   0
         Top             =   360
         Width           =   1935
      End
      Begin VB.TextBox txtNumero 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8880
         MaxLength       =   10
         TabIndex        =   6
         Top             =   1800
         Width           =   1095
      End
      Begin VB.TextBox txtComplemento 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   7
         Top             =   2160
         Width           =   6495
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   1140
         Left            =   1680
         MaxLength       =   255
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   4695
         Width           =   8415
      End
      Begin VB.TextBox txtIDEmpresa 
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
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   1440
         Visible         =   0   'False
         Width           =   615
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
         Left            =   5520
         MaxLength       =   20
         TabIndex        =   19
         Top             =   1440
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   8
         Top             =   2520
         Width           =   6495
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   9
         Top             =   2880
         Width           =   6495
      End
      Begin VB.TextBox txtEstado 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   2
         TabIndex        =   10
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton butTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   3
         Left            =   2640
         Picture         =   "Cadastro_Empresas.frx":2D7D
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   3240
         Width           =   375
      End
      Begin VB.TextBox txtInscricaoEstadual 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   7920
         MaxLength       =   20
         TabIndex        =   1
         Top             =   360
         Width           =   2055
      End
      Begin VB.TextBox txtFantasia 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   3
         Top             =   1080
         Width           =   8295
      End
      Begin VB.PictureBox PictureFoto 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   1935
         Left            =   10080
         ScaleHeight     =   1905
         ScaleWidth      =   3105
         TabIndex        =   17
         Top             =   240
         Width           =   3135
      End
      Begin VB.TextBox txtPathFoto 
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
         Left            =   7440
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   1440
         Visible         =   0   'False
         Width           =   735
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonFoto 
         Height          =   495
         Left            =   10080
         TabIndex        =   12
         Top             =   2280
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   873
         Caption         =   "Incluir Logo"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin MSMask.MaskEdBox MasCep 
         Height          =   300
         Left            =   1680
         TabIndex        =   4
         Top             =   1440
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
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
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Telefones:"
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
         TabIndex        =   38
         Top             =   3600
         Width           =   1050
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Site:"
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
         Left            =   960
         TabIndex        =   36
         Top             =   4320
         Width           =   480
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Email:"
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
         TabIndex        =   34
         Top             =   3960
         Width           =   585
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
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
         Left            =   915
         TabIndex        =   32
         Top             =   720
         Width           =   705
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   4
         Left            =   615
         TabIndex        =   31
         Top             =   1800
         Width           =   1005
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   9
         Left            =   975
         TabIndex        =   30
         Top             =   2520
         Width           =   645
      End
      Begin VB.Label lblCompany 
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
         Index           =   3
         Left            =   1170
         TabIndex        =   29
         Top             =   1440
         Width           =   465
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "CNPJ:"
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
         Index           =   1
         Left            =   960
         TabIndex        =   28
         Top             =   360
         Width           =   615
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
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
         Left            =   840
         TabIndex        =   27
         Top             =   3240
         Width           =   765
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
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
         Index           =   8
         Left            =   840
         TabIndex        =   26
         Top             =   2880
         Width           =   750
      End
      Begin VB.Label labEmpresa 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nro:"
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
         Left            =   8400
         TabIndex        =   25
         Top             =   1800
         Width           =   420
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Complemento:"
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
         Left            =   210
         TabIndex        =   24
         Top             =   2160
         Width           =   1410
      End
      Begin VB.Label lblCompany 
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
         Index           =   5
         Left            =   360
         TabIndex        =   23
         Top             =   4680
         Width           =   1260
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Inscrição Estadual:"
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
         Left            =   6000
         TabIndex        =   22
         Top             =   360
         Width           =   1905
      End
      Begin VB.Label lblCompany 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Fantasia:"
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
         Index           =   32
         Left            =   600
         TabIndex        =   21
         Top             =   1080
         Width           =   1020
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1095
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   1931
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
      Picture         =   "Cadastro_Empresas.frx":4A77
   End
   Begin VB.PictureBox CommandButtonRodape 
      Height          =   495
      Index           =   2
      Left            =   0
      ScaleHeight     =   435
      ScaleWidth      =   2115
      TabIndex        =   42
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   0
      Width           =   2175
   End
   Begin VB.PictureBox CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   12120
      ScaleHeight     =   315
      ScaleWidth      =   555
      TabIndex        =   14
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de empresas."
      Top             =   8280
      Width           =   615
   End
End
Attribute VB_Name = "Cadastro_Empresas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstEmpresas As New ADODB.Recordset
Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "mascep": If IniRegisterResearchCep Then butTable(0).Value = True
                   Case "txtnome": butTable(1).Value = True
                   Case "txtbairro": butTable(2).Value = True
                   Case "txtcidade": butTable(3).Value = True
                   Case "txtestado": butTable(4).Value = True
        End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstEmpresas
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
On Error Resume Next
        rstEmpresas.Close
        Unload Me
End Sub

Private Function FEmpresa(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               
               Case "InscricaoEstadual"
                       If IniValidationStateRegistration Then
                          If Trim(txtEstado.Text) <> vbNullString And Trim(txtInscricaoEstadual.Text) <> vbNullString Then
                             If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                                S_ErroBox "Inscrição Estadual não é valida...", _
                                              "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                              "Validação da Inscrição Estadual..."
                                Flag = False
                            End If
                        End If
                      End If
               Case "Estado"
                      If Trim(txtEstado.Text) <> vbNullString Then
                         Flag = is_States(txtEstado.Text)
                      End If
                      If IniValidationStateRegistration Then
                         If Not is_StateRegistration(txtEstado.Text, txtInscricaoEstadual.Text) Then
                            S_ErroBox "Inscrição Estadual não é valida...", _
                                          "Foi verificado a Inscrição Estadual e a mesma não é valida.  Embora não valida o sistema não a bloqueará.", _
                                          "Validação da Inscrição Estadual..."
                         End If
                      End If
               Case "Email"
                     If Trim(TxtEmailEmpresa.Text) <> vbNullString Then
                        If Not Is_Email(TxtEmailEmpresa.Text) Then
                           S_ErroBox "Caracter que compõem o e-mail está incorreto", _
                                     "Foi localizado na sentença do e-mail algum caracter que não corresponde a forma padrão do e-mail.  Verifique a escrita do e-mail.", _
                                     "Validações de Campos"
                           Flag = False
                       End If
                    End If
               Case "Cep"
                    If Trim(MasCep.Text) <> "_____-___" Then
                       If Not IsNumeric(F_OnlyNumbers(MasCep.Text)) Then
                          S_ErroBox "O Campo somente aceita valores do tipo NÚMERICO.", _
                                    "Este campo é somente de NUMEROS.  Portanto informe somente numeros para que a validação seja aceita.", _
                                    "Validação de Campos"
                          Flag = False
                       Else
                          If IniRegisterResearchCep Then
                             Flag = F_FindCodePost(Me, F_OnlyNumbers(MasCep.Text))
                          End If
                       End If
                    End If
               Case "Fantasia"
                    If Trim(txtFantasia.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                  "O campo Fantasia não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                  "O campo Nome não pode ficar vazio...", _
                                  "Validação de Campos."
                        Flag = False
                    End If
               Case "Cnpj"
                       If Trim(txtCnpj.Text) = vbNullString Then
                          S_ErroBox "O Campo CNPJ não pode ficar Vazio.", _
                                        "Este é um campo chave, ou seja, um campo de busca e diferenciação entre registro, por isso é importante o seu preenchimento.", _
                                        "Validação de Campo..."
                          Flag = False
                       End If
                       
                       'Validacao
                       If Len(F_OnlyNumbers(txtCnpj.Text)) = 11 Then
                             If Not Is_CPF(F_OnlyNumbers(txtCnpj.Text)) Then
                                S_ErroBox "O CPF é invalido", _
                                              "Pela conferência dos números que compoem o CPF, não há validação dos digitos.  Verifique erros de digitação", _
                                              "Validação de Campos..."
                                Flag = False
                             End If
                             If Len(txtCnpj.Text) = 11 Then txtCnpj.Text = Left$(txtCnpj.Text, 3) + "." + Mid$(txtCnpj.Text, 4, 3) + "." + Mid$(txtCnpj.Text, 7, 3) + "-" + Right$(txtCnpj.Text, 2)
                       Else
                             If Not Is_CNPJ(F_OnlyNumbers(txtCnpj.Text)) Then
                                     S_ErroBox "O CNPJ é invalido", _
                                                   "Pela conferência dos números que compõem o CNPJ, não há validação dos digitos.  Verifique erros de digitação.", _
                                                   "Validação de Campos"
                                     Flag = False
                             End If
                             If Len(txtCnpj.Text) = 14 Then txtCnpj.Text = Left$(txtCnpj.Text, 2) + "." + Mid$(txtCnpj.Text, 3, 3) + "." + Mid$(txtCnpj.Text, 6, 3) + "/" + Mid$(txtCnpj.Text, 9, 4) + "-" + Right$(txtCnpj.Text, 2)
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Email": TxtEmailEmpresa.SetFocus
                  Case "InscricaoEstadual": txtInscricaoEstadual.SetFocus
                  Case "Estado": txtEstado.SetFocus
                  Case "Cep": MasCep.SetFocus
                  Case "Fantasia": txtFantasia.SetFocus
                  Case "Nome": txtNome.SetFocus
                  Case "Cnpj": txtCnpj.SetFocus
           End Select
        End If
        
        FEmpresa = Flag
End Function

Private Sub SToLastRegister()
        F_NavigateRegister rstEmpresas, MOVE_LAST, Me
        SToLoad
End Sub

Private Sub SToNextRegister()
        F_NavigateRegister rstEmpresas, MOVE_NEXT, Me
        SToLoad
End Sub
               
Private Sub SToPreviousRegister()
        F_NavigateRegister rstEmpresas, MOVE_PREVIOUS, Me
        SToLoad
End Sub
               
Private Sub SToFirstRegister()
        F_NavigateRegister rstEmpresas, MOVE_FIRST, Me
        SToLoad
End Sub

Private Sub SToSave()
        On Error GoTo GoSToSave
        
        Dim IDEmpresa As Integer
        Dim FlagAll As Boolean
        
        S_Message "Consistindo dos dados para gravação..."
                If Not FEmpresa("InscricaoEstadual") Then GoTo GoSToSave
                If Not FEmpresa("Estado") Then GoTo GoSToSave
                If Not FEmpresa("Email") Then GoTo GoSToSave
                If Not FEmpresa("Fantasia") Then GoTo GoSToSave
                If Not FEmpresa("Nome") Then GoTo GoSToSave
                If Not FEmpresa("Cnpj") Then GoTo GoSToSave
                   
        S_Message "Gravando empresa..."
                With rstEmpresas
                     If Trim(txtIDEmpresa.Text) = vbNullString Then
                        .AddNew
                     Else
                        If .RecordCount > 0 Then .MoveFirst
                           .Find "ID_Empresa=" & txtIDEmpresa.Text
                           If Not .EOF Then
                              If MsgBox("Deseja alterar a empresa?", _
                                 vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
                                 "Pedido de Alteração...") = vbNo Then
                                 GoTo GoSToSave
                              End If
                           End If
                      End If
                        
                      !CNPJ = IIf(Trim(txtCnpj.Text) = vbNullString, Null, txtCnpj.Text)
                      !InscricaoEstadual = IIf(Trim(txtInscricaoEstadual.Text) = vbNullString, Null, txtInscricaoEstadual.Text)
                      !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                      !Fantasia = IIf(Trim(txtFantasia.Text) = vbNullString, Null, txtFantasia.Text)
                      !cep = IIf(Trim(MasCep.Text) = vbNullString, Null, MasCep.Text)
                      !Endereco = IIf(Trim(txtEndereco.Text) = vbNullString, Null, txtEndereco.Text)
                      !numero = IIf(Trim(txtNumero.Text) = vbNullString, Null, txtNumero.Text)
                      !Complemento = IIf(Trim(txtComplemento.Text) = vbNullString, Null, txtComplemento.Text)
                      !Bairro = IIf(txtBairro.Text = vbNullString, Null, txtBairro.Text)
                      !Cidade = IIf(Trim(txtCidade.Text) = vbNullString, Null, txtCidade.Text)
                      !Estado = IIf(Trim(txtEstado.Text) = vbNullString, Null, txtEstado.Text)
                      !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                      !EmailEmpresa = IIf(Trim(TxtEmailEmpresa.Text) = vbNullString, Null, TxtEmailEmpresa.Text)
                      !Site = IIf(Trim(txtSite.Text) = vbNullString, Null, txtSite.Text)
                      !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                        
                      If Trim(txtPathFoto.Text) <> vbNullString Then
                         On Error Resume Next
                         S_SalveImage !Logotipo, txtPathFoto.Text
                      End If
                      If IsNull(!DataCadastro) Then !DataCadastro = Date
                      .Update
                      
                      txtIDEmpresa.Text = !ID_Empresa
                End With
                        
                MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                SPosicionamento
                        
GoSToSave:
           S_EndOFMessage
End Sub

Private Sub SToNew()
         On Error GoTo errGoSToNew
         For Each Controles In Me.Controls
             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
         Next
         PictureFoto.Picture = LoadPicture()
         txtCnpj.SetFocus
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
        On Error GoTo GoSToLoad

        SToNew
                    
        With rstEmpresas
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
               
               S_Message "Carregando do informação do banco de dados..."
                        txtIDEmpresa.Text = !ID_Empresa
                        If Not IsNull(!CNPJ) Then txtCnpj.Text = !CNPJ
                        If Not IsNull(!InscricaoEstadual) Then txtInscricaoEstadual.Text = !InscricaoEstadual
                        If Not IsNull(!Nome) Then txtNome.Text = !Nome
                        If Not IsNull(!Fantasia) Then txtFantasia.Text = !Fantasia
                        If Not IsNull(!cep) Then MasCep.Mask = vbNullString: MasCep.Text = !cep
                        If Not IsNull(!Endereco) Then txtEndereco.Text = !Endereco
                        If Not IsNull(!numero) Then txtNumero.Text = !numero
                        If Not IsNull(!Complemento) Then txtComplemento.Text = !Complemento
                        If Not IsNull(!Bairro) Then txtBairro.Text = !Bairro
                        If Not IsNull(!Cidade) Then txtCidade.Text = !Cidade
                        If Not IsNull(!Estado) Then txtEstado.Text = !Estado
                        If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                        If Not IsNull(!EmailEmpresa) Then TxtEmailEmpresa.Text = !EmailEmpresa
                        If Not IsNull(!Site) Then txtSite.Text = !Site
                        If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                        If Not IsNull(!Logotipo) Then
                           Set Me.PictureFoto.Picture = F_RecoverImage(!Logotipo)
                           mcroundbuttonFoto.Caption = "Remove &Logo"
                        Else
                           Me.PictureFoto.Picture = LoadPicture()
                           mcroundbuttonFoto.Caption = "Incluir &Logo"
                        End If
        End With
        
GoSToLoad:
        S_EndOFMessage
End Sub


Private Sub butCep_Click()

On Error Resume Next
        If MasCep.Text <> "_____-___" Then
           F_Cep F_OnlyNumbers(MasCep.Text)
           If CEP_Retorno = "1" Then
                If Not IsNull(CEP_Rua) Then txtEndereco.Text = CEP_Logradouro
                If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                If Not IsNull(CEP_Bairro) Then txtBairro.Text = CEP_Bairro
                If Not IsNull(CEP_Cidade) Then txtCidade.Text = CEP_Cidade
                If Not IsNull(CEP_Estado) Then txtEstado.Text = CEP_Estado
                txtEndereco.SetFocus
           Else
                S_ErroBox "CEP não encontrado na base dos Correios.", _
                          "Informe um CEP existente.", _
                          "Validação de CEP"
                MasCep.SetFocus
           End If
        End If
End Sub


Private Sub mcroundbuttonFoto_Click()
        If Left(mcroundbuttonFoto.Caption, 1) = "R" Then
           PictureFoto.Picture = LoadPicture()
           mcroundbuttonFoto.Caption = "Incluir &Logomarca"
        Else
            With HBSLoc.diaCaminhos
                 .DialogTitle = "Indique qual imagem deseja agregar."
                 .InitDir = App.Path
                 .FileName = "*.JPG; *.BMP; *.GIF; *.JPEG"
                 .Action = 2

                 If Not .CancelError Then
                    txtPathFoto.Text = .FileName
                    If Dir$(txtPathFoto.Text) <> vbNullString Then
                       PictureFoto.Picture = LoadPicture(txtPathFoto.Text)
                    End If
                    mcroundbuttonFoto.Caption = "Remove &Logomarca"
                 Else
                    PictureFoto.Picture = LoadPicture()
                    mcroundbuttonFoto.Caption = "Incluir &Logomarca"
                 End If
            End With
        End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF3: SToKeyPress
               Case vbKeyF7: SToSave
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
               
        S_Message "Acionando Janela de Empresas..."
                  Let VersaoWin = "V1.0.0.0 - Cadastro de Empresas"
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Empresas", "Empresas", False, False
                  Me.Top = 60
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Empresas") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * from Cadastro_Empresas " & _
                                "Where Cadastro_Empresas.FlagExclusao=False " & _
                                "Order By Cadastro_Empresas.Nome"
                                       
        S_Message "Abrindo o arquivo de Empresas..."
                  Set rstEmpresas = CreateObject("ADODB.RecordSet")
                  Set rstEmpresas.ActiveConnection = CnnConexao
                      rstEmpresas.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Posicionamento de registro..."
                  SToLoad
                  txtCnpj.SetFocus
errGoForm_Load:
        S_EndOFMessage
          Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstEmpresas.Close
        Set rstEmpresas = Nothing
End Sub

Private Sub MasCep_GotFocus()
        With MasCep
            .SelLength = MasCep.MaxLength
            .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub MasCep_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Cep") Then txtEndereco.SetFocus
        End If
End Sub

Private Sub MasCep_LostFocus()
        MasCep.BackColor = IniColorLostFocus
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
               Case 9: SToExit
               Case 7: SToSave
        End Select
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub

Private Sub txtAutomatico_Change()
        S_Message "Ativando auto busca pelo ID do Empresa..."
                If Trim(txtAutomatico.Text) <> vbNullString Then
                   With rstEmpresas
                          If .RecordCount > 0 Then .MoveFirst
                          .Find "ID_Empresa=" & txtAutomatico.Text
                          If Not .EOF Then SToLoad
                   End With
                End If
                        
        S_EndOFMessage
End Sub

Private Sub txtBairro_GotFocus()
        With txtBairro
            .SelLength = txtBairro.MaxLength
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
        txtCidade.SelLength = txtCidade.MaxLength
        txtCidade.BackColor = IniColorGoFocus
End Sub

Private Sub txtCidade_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtEstado.SetFocus
End Sub

Private Sub txtCidade_LostFocus()
        txtCidade.BackColor = IniColorLostFocus
End Sub

Private Sub txtCnpj_Change()
        mcroundbuttonFoto.Enabled = Len(txtCnpj.Text) > 0
End Sub

Private Sub txtCnpj_GotFocus()
        With txtCnpj
             .SelLength = txtCnpj.MaxLength
             .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtCnpj_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Cnpj") Then
              With rstEmpresas
                     If .RecordCount > 0 Then .MoveFirst
                     .Find "Cnpj=" & txtCnpj.Text
                     If Not .EOF Then
                        SToLoad
                     End If
              End With
              txtInscricaoEstadual.SetFocus
           End If
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCnpj_LostFocus()
        txtCnpj.BackColor = IniColorLostFocus
End Sub

Private Sub txtComplemento_GotFocus()
        With txtComplemento
            .SelLength = txtComplemento.MaxLength
            .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtBairro.SetFocus
End Sub

Private Sub txtComplemento_LostFocus()
        txtComplemento.BackColor = IniColorLostFocus
End Sub

Private Sub TxtEmailEmpresa_GotFocus()
        With TxtEmailEmpresa
             .SelLength = txtEndereco.MaxLength
             .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub TxtEmailEmpresa_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then
             txtSite.SetFocus
         Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
         End If
End Sub

Private Sub TxtEmailEmpresa_LostFocus()
        TxtEmailEmpresa.BackColor = IniColorLostFocus
End Sub

Private Sub txtEndereco_GotFocus()
        With txtEndereco
             .SelLength = txtEndereco.MaxLength
             .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtNumero.SetFocus
End Sub

Private Sub txtEndereco_LostFocus()
        txtEndereco.BackColor = IniColorLostFocus
End Sub

Private Sub txtEstado_GotFocus()
        With txtEstado
            .SelLength = txtEstado.MaxLength
            .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Estado") Then txtTelefone.SetFocus
        End If
End Sub

Private Sub txtEstado_LostFocus()
        txtEstado.BackColor = IniColorLostFocus
End Sub

Private Sub txtFantasia_GotFocus()
        With txtFantasia
            .SelLength = txtFantasia.MaxLength
            .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtFantasia_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            MasCep.SetFocus
        End If
End Sub

Private Sub txtFantasia_LostFocus()
        txtFantasia.BackColor = IniColorLostFocus
End Sub


Private Sub txtInscricaoestadual_GotFocus()
        With txtInscricaoEstadual
              .SelLength = txtInscricaoEstadual.MaxLength
             .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtInscricaoestadual_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("InscricaoEstadual") Then txtNome.SetFocus
        End If
End Sub

Private Sub txtInscricaoestadual_LostFocus()
        txtInscricaoEstadual.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & " - " & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        With txtNome
             .SelLength = txtNome.MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FEmpresa("Nome") Then
              If Trim(txtIDEmpresa.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstEmpresas
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then
                                    SToLoad
                                 End If
                          End With
                 S_EndOFMessage
              End If
              txtFantasia.SetFocus
           End If
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
        If Trim(txtFantasia.Text) = vbNullString Then txtFantasia.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
End Sub


Private Sub txtNumero_GotFocus()
        With txtNumero
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           txtComplemento.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtNumero_LostFocus()
        txtNumero.BackColor = IniColorLostFocus
End Sub

Private Sub txtObservacao_GotFocus()
        With txtObservacao
            .SelLength = txtObservacao.MaxLength
            .BackColor = IniColorGoFocus
        End With
        
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtSite_GotFocus()
        With txtSite
             .SelLength = .MaxLength
             .BackColor = IniColorLostFocus
        End With

End Sub

Private Sub txtSite_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            txtObservacao.SetFocus
         Else
             KeyAscii = Asc(LCase$(Chr$(KeyAscii)))
         End If
End Sub

Private Sub txtSite_LostFocus()
         txtSite.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone_GotFocus()
        With txtTelefone
             .SelLength = .MaxLength
             .BackColor = IniColorLostFocus
        End With
        
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then TxtEmailEmpresa.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
        txtTelefone.BackColor = IniColorLostFocus
End Sub
