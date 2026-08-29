VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ConsultaSimples 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta Simples "
   ClientHeight    =   6555
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8415
   Icon            =   "Eventos_ConsultaSimples.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   8415
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCaixa 
      BackColor       =   &H00FF8080&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5295
      Index           =   0
      Left            =   -60
      TabIndex        =   3
      Top             =   1200
      Width           =   8535
      Begin VB.TextBox txtCodigoBarra 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   9
         Top             =   960
         Width           =   7935
      End
      Begin mccommandv102.mcroundbutton btnSair 
         Height          =   615
         Left            =   6000
         TabIndex        =   4
         Top             =   4080
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   1085
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Eventos_ConsultaSimples.frx":058A
         BackColor       =   16761024
         ForeColor       =   8388608
      End
      Begin VB.Label lblCodigoBarra 
         BackStyle       =   0  'Transparent
         Caption         =   "Informe o código de barra:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   7935
      End
      Begin VB.Label lblProduto 
         BackStyle       =   0  'Transparent
         Caption         =   "Produto: COCA COLA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   240
         TabIndex        =   7
         Top             =   1680
         Width           =   7935
      End
      Begin VB.Label lblPreco 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor R$ 3,85"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3000
         TabIndex        =   6
         Top             =   3000
         Width           =   5175
      End
   End
   Begin VB.Frame fraTitulo 
      BackColor       =   &H00800000&
      ClipControls    =   0   'False
      ForeColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   -120
      TabIndex        =   0
      Tag             =   "Consulta Simples"
      Top             =   0
      Width           =   8655
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Consulta Simples de Produto"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   855
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   8175
      End
      Begin VB.Label lblOperador 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Operador: BLa Bla Bla"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   330
         Left            =   12000
         TabIndex        =   2
         Top             =   240
         Width           =   2865
      End
      Begin VB.Label lblNroCaixa 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Terminal: 01 - Caixa: 55"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   330
         Left            =   11880
         TabIndex        =   1
         Top             =   720
         Width           =   2985
      End
   End
End
Attribute VB_Name = "ConsultaSimples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub sBuscaProduto()
        Dim SentencaSql As String
        
On Error GoTo errsBuscaProduto
            
        If txtCodigoBarra.Text = vbNullString Then
           MsgBox "Não foi informado o código de barra", vbOKOnly, "Falta informação"
           GoTo saidaPorValidacao
        End If
        

'        CnnConexao.LetSideCursorLocation = 1
'        CnnConexao.letPathDataBase = IniPathDataBase
       'CnnConexao.LetServerName = BancoDeDadosAccess2007
           
        Dim rstBuscaProduto As ADODB.Recordset
        Let SentencaSql = "           SELECT DescricaoResumida, ValorVenda From PDV_Cadastro_Produtos "
        Let SentencaSql = SentencaSql + "Where CodigoBarra = '" + Trim(txtCodigoBarra.Text) + "'"
        
        Set rstBuscaProduto = CnnConexao.Execute(SentencaSql)
        If rstBuscaProduto Is Nothing Then
           MsgBox "A busca não retornou nada", vbOKOnly, "Falha na busca"
           GoTo saidaPorValidacao
        End If
        
        If rstBuscaProduto.RecordCount = 0 Then
           MsgBox "Produto não localizado", vbOKOnly, "Falha na busca"
           GoTo saidaPorValidacao
        End If
        
        lblProduto.Caption = IIf(IsNull(rstBuscaProduto!DescricaoResumida), "não localizado", rstBuscaProduto!DescricaoResumida)
        lblPreco.Caption = "Preço: R$ " + IIf(IsNull(rstBuscaProduto!ValorVenda), "0,00", Format(rstBuscaProduto!ValorVenda, cMaskCurrency))
        
        'CnnConexao.FechaConexaoDB
        Exit Sub
        
saidaPorValidacao:
        lblProduto.Caption = vbNullString
        lblPreco.Caption = "R$ 0,00"
        Exit Sub
        
errsBuscaProduto:
            ' CnnConexao.Close
End Sub

Private Sub sSair()
        S_EndOFMessage
        Unload Me
End Sub

Private Sub btnSair_Click()
        sSair
End Sub

Private Sub Form_Activate()
        txtCodigoBarra.SetFocus
End Sub

Private Sub Form_Initialize()
       ' Set clToolKit = New clZuardinaToolsKit
       ' Set clValidacao = New clZuardinaValidation
       ' Set CnnConexao = New clZuardinaDB
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
'        If KeyAscii = vbKeyEscape Then
'           sSair
'        End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF8
                    txtCodigoBarra.Text = vbNullString
                    txtCodigoBarra.SetFocus
               Case vbKeyEscape: btnSair_Click
        End Select
End Sub

Private Sub Form_Load()
        'AplicaSkin Me
        txtCodigoBarra.Text = vbNullString
        lblProduto.Caption = vbNullString
        lblPreco.Caption = "0,00"
        Show
        'Screen.MousePointer = vbHourglass
End Sub


Private Sub txtCodigoBarra_GotFocus()
        txtCodigoBarra.SelLength = txtCodigoBarra.MaxLength
        txtCodigoBarra.BackColor = vbYellow
End Sub

Private Sub txtCodigoBarra_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then sBuscaProduto
        
End Sub

Private Sub txtCodigoBarra_LostFocus()
        txtCodigoBarra.BackColor = vbWhite
End Sub
