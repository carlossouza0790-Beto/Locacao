VERSION 5.00
Begin VB.Form EventosPedidosBalcaoExcluirItens 
   ClientHeight    =   2535
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   5355
   ControlBox      =   0   'False
   DrawStyle       =   6  'Inside Solid
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   5355
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtNumeroItem 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   120
      MaxLength       =   10
      TabIndex        =   0
      Text            =   "0"
      Top             =   1080
      Width           =   5175
   End
   Begin VB.Label lblExclude 
      Alignment       =   2  'Center
      Caption         =   "Informe o número do item a ser cancelado."
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   5055
   End
End
Attribute VB_Name = "EventosPedidosBalcaoExcluirItens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Grade As MSHFlexGrid
Private NumeroDaLinhaExcluida As Integer
Private IDDoProduto As Integer
Private DescricaoProduto As String
Private QuantidadeDoProduto As String
Private ValorUnitarioDoProduto As Double
Private ValorTotaldoItem As Double
Private MessageString As String

Public Property Get ItemExcluido() As Integer
       ItemExcluido = txtNumeroItem.Text
End Property
Public Property Get getNumeroDaLinhaExcluida() As Integer
       getNumeroDaLinhaExcluida = NumeroDaLinhaExcluida
End Property
Public Property Get getIDDoProduto() As Integer
       getIDDoProduto = IDDoProduto
End Property
Public Property Get getDescricaoProduto() As String
       getDescricaoProduto = DescricaoProduto
End Property
Public Property Get getQuantidadeDoProduto() As Integer
       getQuantidadeDoProduto = QuantidadeDoProduto
End Property
Public Property Get getValorUnitarioDoProduto() As Double
       getValorUnitarioDoProduto = ValorUnitarioDoProduto
End Property
Public Property Get getValorTotaldoItem() As Double
       getValorTotaldoItem = ValorTotaldoItem
End Property
Public Property Get getMessage() As String
       getMessage = MessageString
End Property

Private Sub SToExit()
        Unload Me
End Sub
Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF9:  SToExit
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        S_BackColor Me
        With txtNumeroItem
             .SelLength = .MaxLength
             .BackColor = vbYellow
        End With
End Sub

Private Sub txtNumeroItem_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If txtNumeroItem.Text <> vbNullString Then
'                With EventosPedidosBalcao
'                     .letExcluirItem = txtNumeroItem.Text
'                     Unload Me
'                End With
           End If
        End If
End Sub

Private Function FExclude(argItem As Integer) As Boolean
        Dim IDProdutoNaGrade As Integer
        Dim FlagFor As Boolean
        
        'Procura a linha na grade
        Dim CountFor As Integer
        With Grade
            For CountFor = 1 To .Rows - 1
                If .TextMatrix(CountFor, 1) = txtNumeroItem.Text Then
                   IDProdutoNaGrade = .TextMatrix(CountFor, 0)
                   NumeroDaLinhaExcluida = .TextMatrix(CountFor, 1)
                   DescricaoProduto = "Item " & .TextMatrix(CountFor, 1) & " Cancelado."
                   QuantidadeDoProduto = .TextMatrix(CountFor, 3)
                   ValorUnitarioDoProduto = .TextMatrix(CountFor, 4)
                   ValorTotaldoItem = .TextMatrix(CountFor, 5)
                   
                   FlagFor = True
                   Exit For
                End If
            Next
            
            If Not FlagFor Then
               MessageString = "Item não encontrado."
               Exit Function
            End If
        End With
 
        Dim rstExclude As New ADODB.Recordset
        Dim SentencaSql As String
        
        SentencaSql = "Select * From PDV_VendasItens " & _
                      "Where PDV_VendasItens.ID_PDVVendasItens=" & IDProdutoNaGrade
        
        Set rstExclude = CreateObject("ADODB.Recordset")
            rstExclude.ActiveConnection = CnnConexao
        rstExclude.Open SentencaSql, , adOpenForwardOnly, adLockReadOnly
        With rstExclude
             If .RecordCount > 0 Then
                .MoveLast: .MoveFirst
                
                .Find "ID_PDVVendasItens=" & argItem
                If Not .EOF Then
                   !FlagCancelado = True
                   .Update
                   FExclude = True
                Else
                   FExclude = False
                End If
             End If
             
             .Close
        End With
        
        Set rstExclude = Nothing
        
        Unload Me
End Function

