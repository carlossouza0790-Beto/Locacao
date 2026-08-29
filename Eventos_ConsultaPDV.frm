VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form EventosPedidosBalcaoConsulta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Produtos - Frente de Caixa"
   ClientHeight    =   9075
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11610
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Eventos_ConsultaPDV.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtBusca 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   0
      MaxLength       =   100
      TabIndex        =   0
      ToolTipText     =   "Descricao do Produto"
      Top             =   0
      Width           =   11535
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsulta 
      Height          =   8415
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   14843
      _Version        =   393216
      FixedCols       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   18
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
Attribute VB_Name = "EventosPedidosBalcaoConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private ClFrenteDeCaixa As New ClFrenteDeCaixa

Dim FlagEnter As Boolean

Private Sub TitleGridTotal()
        With MSHFlexGridConsulta
             .Clear: .Rows = 1: .Cols = 4: .Row = 0
             .Col = 0: .ColWidth(0) = 0
             .Col = 1: .ColWidth(1) = 9090
             .Col = 2: .ColWidth(2) = 2100
             .Col = 3: .ColWidth(3) = 0
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyF9:  SToExit
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error Resume Next
        
        S_BackColor Me
        Set ClFrenteDeCaixa = New ClFrenteDeCaixa
        TitleGridTotal
        txtBusca.SetFocus
End Sub
Private Sub SMarcarCelulaAtiva(Coluna As Integer, Linha As Integer, Grade As MSHFlexGrid)
        Dim Forloop As Integer
        Dim SimNao As Boolean
        Dim CorAUsar
        Let SimNao = True

        Let CorAUsar = IIf(F_EImpar(Linha), &HE0E0E0, &H80000005)
        For Forloop = 0 To Grade.Rows - 1
            Grade.Row = Forloop
            Grade.CellBackColor = vbWhite
        Next

        Grade.Refresh
        For Forloop = 0 To Grade.Cols - 1
            Grade.Row = Linha
            Grade.Col = Forloop
            Grade.CellBackColor = CorAUsar
        Next
        Grade.Col = Coluna: Grade.CellBackColor = RGB(255, 255, 0)
End Sub

Private Sub MSHFlexGridConsulta_Click()
        SMarcarCelulaAtiva MSHFlexGridConsulta.Col, MSHFlexGridConsulta.Row, MSHFlexGridConsulta
End Sub

Private Sub MSHFlexGridConsulta_DragDrop(Source As Control, X As Single, Y As Single)
        SMarcarCelulaAtiva MSHFlexGridConsulta.Col, MSHFlexGridConsulta.Row, MSHFlexGridConsulta
End Sub

Private Sub MSHFlexGridConsulta_EnterCell()
        SMarcarCelulaAtiva MSHFlexGridConsulta.Col, MSHFlexGridConsulta.Row, MSHFlexGridConsulta
End Sub

Private Sub MSHFlexGridConsulta_GotFocus()
        SMarcarCelulaAtiva MSHFlexGridConsulta.Col, MSHFlexGridConsulta.Row, MSHFlexGridConsulta
End Sub

Private Sub MSHFlexGridConsulta_KeyPress(KeyAscii As Integer)
        Dim rstProdutos As New ADODB.Recordset
        
        On Error GoTo errMshflexGridConsulta
        With MSHFlexGridConsulta
             Select Case KeyAscii
                    Case vbKeyReturn
                         If .Rows > 1 Then
                             With EventosPedidosBalcao
                                 .letConsultaPreco = MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Row, 3)
                                 Unload Me
                            End With
                         Else
                            If IsNumeric(txtBusca.Text) Then
                               FlagEnter = False
                               With ClFrenteDeCaixa
                                   .letPathDataBase = IniPathDataBase
                                   .letIDEmpresa = EmpresaID
                                   .letBusca = Left(txtBusca.Text, 13)
                                   Set rstProdutos = .BuscaProduto("CodigoBarra")
                                   TitleGridTotal
                                   txtBusca.Text = vbNullString
                                   With rstProdutos
                                        If .RecordCount > 0 Then
                                           Do While Not .EOF
                                                    MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 0) = !ID_Produto
                                                    MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 1) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida & !Tamanho)
                                                    MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 2) = Format(!ValorVenda, cMaskCurrency)
                                                    MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 3) = IIf(IsNull(!CodigoBarra), vbNullString, !CodigoBarra)
                                                    MSHFlexGridConsulta.AddItem vbNullString
                                                    
                                                    .MoveNext
                                           Loop
                                        End If
                                   End With
                               End With
                             Else
                                 MsgBox "não é numerico"
                             End If
                         End If
                    Case vbKeyBack
                         If Trim(txtBusca.Text) <> vbNullString Then
                            txtBusca.Text = Left(txtBusca.Text, Len(txtBusca.Text) - 1)
                            If txtBusca.Text = vbNullString Then
                               TitleGridTotal
                            End If
                         Else
                            TitleGridTotal
                         End If
                    Case Else
                         If KeyAscii = 8 Or KeyAscii = 9 Or KeyAscii = 10 Or KeyAscii = 13 Then
                            KeyAscii = 0
                         End If
                         txtBusca.Text = txtBusca.Text + Chr(KeyAscii)
             End Select
             .Row = 0: .Col = 1
             .SetFocus
        End With
        
errMshflexGridConsulta:
End Sub

Private Sub MSHFlexGridConsulta_KeyUp(KeyCode As Integer, Shift As Integer)
    SMarcarCelulaAtiva MSHFlexGridConsulta.Col, MSHFlexGridConsulta.Row, MSHFlexGridConsulta
End Sub

Private Sub txtBusca_Change()
        Dim rstProdutos As New ADODB.Recordset
        
        On Error GoTo errBusca
        
        Let FlagEnter = False
        If txtBusca.Text <> vbNullString Then
            With ClFrenteDeCaixa
                 .letPathDataBase = IniPathDataBase
                 .letIDEmpresa = EmpresaID
                 .letBusca = UCase(txtBusca.Text) & "%"
                 Set rstProdutos = .BuscaProduto("Descricao")
                 TitleGridTotal
                 With rstProdutos
                      If .RecordCount > 0 Then
                         Do While Not .EOF
                                  MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 0) = !ID_Produto
                                  MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 1) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                  MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 2) = Format(!ValorVenda, cMaskCurrency)
                                  MSHFlexGridConsulta.TextMatrix(MSHFlexGridConsulta.Rows - 1, 3) = IIf(IsNull(!CodigoBarra), vbNullString, !CodigoBarra)
                                  MSHFlexGridConsulta.AddItem vbNullString
                                  
                                  .MoveNext
                         Loop
                      End If
                 End With
            End With
        End If
        MSHFlexGridConsulta.Row = 1
        MSHFlexGridConsulta.Col = 1
        MSHFlexGridConsulta.SetFocus
        
errBusca:
End Sub

Private Sub txtBusca_GotFocus()
        With txtBusca
             .BackColor = IniColorGoFocus
             .SelLength = .MaxLength
        End With
End Sub



