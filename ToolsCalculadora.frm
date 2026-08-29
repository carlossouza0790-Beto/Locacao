VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Begin VB.Form ToolsCalculadora 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Calculadora"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6795
   ClipControls    =   0   'False
   Icon            =   "ToolsCalculadora.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   306.901
   ScaleMode       =   0  'User
   ScaleWidth      =   427.55
   Begin VB.CommandButton CommandCalculadora 
      Caption         =   "&Sair"
      Height          =   495
      Left            =   5295
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   3960
      Width           =   1455
   End
   Begin VB.Frame FrameCalculadora 
      Caption         =   "Resolução"
      Height          =   2655
      Left            =   3360
      TabIndex        =   24
      Top             =   1080
      Width           =   3375
      Begin VB.TextBox txtCalc 
         Height          =   2295
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   25
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.CommandButton CommandButtonSqr 
      Caption         =   "Sqr"
      Height          =   412
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Raiz Quadrada"
      Top             =   1800
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonSin 
      Caption         =   "Sin"
      Height          =   412
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Seno"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonCos 
      Caption         =   "Cos"
      Height          =   412
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Cosseno"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonLog 
      Caption         =   "Log"
      Height          =   412
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Log"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonInverso 
      Caption         =   "1/X"
      Height          =   412
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Inverso do número"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDividir 
      Caption         =   "/"
      Height          =   412
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Divisão"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonMultiplicar 
      Caption         =   "*"
      Height          =   412
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Multiplicação"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonSubtrair 
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   412
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Subtração"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonAdicao 
      Caption         =   "+"
      Height          =   412
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Adição"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonIgual 
      Caption         =   "="
      Height          =   412
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Igual"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonPonto 
      Caption         =   "."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   412
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Ponto"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "0"
      Height          =   412
      Index           =   9
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "0"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "3"
      Height          =   412
      Index           =   8
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "3"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "2"
      Height          =   412
      Index           =   7
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "2"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "1"
      Height          =   412
      Index           =   6
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "1"
      Top             =   2760
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "6"
      Height          =   412
      Index           =   5
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "6"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "5"
      Height          =   412
      Index           =   4
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "5"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "4"
      Height          =   412
      Index           =   3
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "4"
      Top             =   2280
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "9"
      Height          =   412
      Index           =   2
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "9"
      Top             =   1800
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "8"
      Height          =   412
      Index           =   1
      Left            =   600
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "8"
      Top             =   1800
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonDigito 
      Caption         =   "7"
      Height          =   412
      Index           =   0
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "7"
      Top             =   1800
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonSinal 
      Caption         =   "+/-"
      Height          =   412
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Inverter sinal"
      Top             =   3240
      Width           =   420
   End
   Begin VB.CommandButton CommandButtonLimpar 
      Caption         =   "C"
      Height          =   412
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Limpar a tela"
      Top             =   1800
      Width           =   900
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   1614
      BackColor       =   14737632
      BorderStyle     =   1
      BeginProperty FontCaption {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      Picture         =   "ToolsCalculadora.frx":030A
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   2
      X1              =   0
      X2              =   460.584
      Y1              =   261.019
      Y2              =   261.019
   End
   Begin VB.Label LabelTela 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000009&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   1200
      Width           =   3015
   End
End
Attribute VB_Name = "ToolsCalculadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Valor1 As Double, valor2 As Double
Dim ValorInformado As Double
Dim ValorAtual As Double

Dim FlagPrimeiraDigitacao As Boolean

Dim Operacao As String
Dim LimparTela As Boolean
Dim Resultado As Double

Private Sub SToExit()
          Unload Me
End Sub

Private Sub CommandButtonAdicao_Click()
         Let ValorInformado = ValorInformado + CDbl(LabelTela.Caption)
         Let Operacao = "+"
         txtCalc.Text = txtCalc.Text & LabelTela.Caption & Space(1) & Operacao & vbCrLf '& Space(1) & ValorAtual '& " = " & Space(1) & Resultado & vbCrLf
         LabelTela.Caption = ""
End Sub

Private Sub CommandButtonCos_Click()
            Dim Valor As Double
            
            If LabelTela.Caption = vbNullString Then
               S_ErroBox "Insira um valor", _
                             "Não deixe de informa uma valor", _
                             "Validação de Campos"
            Else
                Let ValorInformado = Cos(CDbl(LabelTela.Caption))
                txtCalc.Text = txtCalc.Text & "Cos(" & CDbl(LabelTela.Caption) & ") = " & ValorInformado & vbCrLf
                LabelTela.Caption = ""
                LimparTela = True
            End If
End Sub

Private Sub CommandButtonDigito_Click(Index As Integer)
            If LimparTela Then
               LabelTela.Caption = vbNullString
               LimparTela = False
            End If
            
            LabelTela.Caption = LabelTela.Caption + CommandButtonDigito(Index).Caption
End Sub

Private Sub CommandButtonDigito_GotFocus(Index As Integer)
          Dim CountFor As Integer
          
          For CountFor = 0 To CommandButtonDigito.Count - 1
               CommandButtonDigito(CountFor).BackColor = RGB(192, 223, 239)
          Next
          
          CommandButtonDigito(Index).BackColor = RGB(255, 223, 85)
End Sub

Private Sub CommandButtonDigito_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
          Dim CountFor As Integer
          
          For CountFor = 0 To CommandButtonDigito.Count - 1
               CommandButtonDigito(CountFor).BackColor = RGB(192, 223, 239)
          Next
          
          CommandButtonDigito(Index).BackColor = RGB(255, 223, 85)
End Sub

Private Sub CommandButtonDividir_Click()
         'on error GoTo errCommandButtonDividir
         
         Let ValorInformado = ValorInformado / CDbl(LabelTela.Caption)
         Let Operacao = "/"
         txtCalc.Text = txtCalc.Text & LabelTela.Caption & Space(1) & Operacao & vbCrLf
         LabelTela.Caption = ""
         Exit Sub
         
errCommandButtonDividir:
         S_ErroBox "Erro em operação de divisão com ZERO", _
                       "Refaça sua conta", _
                       "Validação de Informações"
End Sub

Private Sub CommandButtonIgual_Click()
            'on error GoTo manipular
            
            'txtCalc.Text = txtCalc.Text & ValorInformado & Space(1) & Operacao & Space(1) & LabelTela.Caption & " = "
            txtCalc.Text = txtCalc.Text & LabelTela.Caption & Space(1) & "(" & Operacao & ") = "
            Select Case Operacao
                     Case "+": Let ValorInformado = ValorInformado + CDbl(LabelTela.Caption)
            End Select
            'If Operacao = "+" Then Resultado = Valor1 + valor2
            'If Operacao = "*" Then Resultado = Valor1 * valor2
            'If Operacao = "-" Then Resultado = Valor1 - valor2
            
            If Operacao = "/" And valor2 <> 0 Then
               Resultado = Valor1 / valor2
            End If
            
            LabelTela.Caption = Resultado
            txtCalc.Text = txtCalc.Text & Space(1) & Format(ValorInformado, cMaskCurrency) & vbCrLf
            'txtCalc.Text = txtCalc.Text & Valor1 & Space(1) & Operacao & Space(1) & valor2 & " = " & Space(1) & Resultado & vbCrLf
            LimparTela = True
            Exit Sub
            
manipular:
            S_ErroBox "Esta operação causou um erro", _
                          "Erro Original " & Err.Description, _
                          "Validação de operação"
            LabelTela.Caption = "ERROR"
            LimparTela = True
End Sub

Private Sub CommandButtonInverso_Click()
            If Val(LabelTela.Caption) <> 0 Then LabelTela.Caption = 1 / CDbl(LabelTela.Caption)
            LimparTela = True
End Sub

Private Sub CommandButtonLimpar_Click()
            txtCalc.Text = vbNullString
            LabelTela.Caption = vbNullString
            Let ValorInformado = 0
End Sub

Private Sub CommandButtonLog_Click()
        Dim Valor As Double
        
        'on error GoTo logerro
        
        Let ValorInformado = Log(CDbl(LabelTela.Caption))
        txtCalc.Text = txtCalc.Text & "Log(" & CDbl(LabelTela.Caption) & ") = " & ValorInformado & vbCrLf
        LabelTela.Caption = ""
        LimparTela = True
        Exit Sub
       
logerro:
        S_ErroBox "Houve um erro na operação", _
                      "Verifique o que ocasionou o erro", _
                      "Validação de operação"
        LimparTela = True
End Sub

Private Sub CommandButtonMultiplicar_Click()
         Let ValorInformado = ValorInformado * CDbl(LabelTela.Caption)
         Let Operacao = "*"
         txtCalc.Text = txtCalc.Text & LabelTela.Caption & Space(1) & Operacao & vbCrLf
         LabelTela.Caption = ""
End Sub

Private Sub CommandButtonPonto_Click()
        If InStr(LabelTela.Caption, ",") Then
            Exit Sub
        Else
            LabelTela.Caption = LabelTela.Caption + ","
        End If
End Sub

Private Sub CommandButtonSin_Click()
        Dim Valor As Double
        
        If LabelTela.Caption = "" Then
            S_ErroBox "Insira um valor !", _
                          "Informe um valor válido", _
                          "Validação de Operação"
        Else
             Let ValorInformado = Sin(CDbl(LabelTela.Caption))
             txtCalc.Text = txtCalc.Text & "Seno(" & CDbl(LabelTela.Caption) & ") = " & ValorInformado & vbCrLf
             LabelTela.Caption = ""
             LimparTela = True
        End If
End Sub

Private Sub CommandButtonSinal_Click()
        LabelTela.Caption = -CDbl(LabelTela.Caption)
End Sub

Private Sub CommandButtonSqr_Click()
        Dim Valor As Double
        
        'on error GoTo manipula:
        
        If CDbl(LabelTela.Caption) < 0 Then
           S_ErroBox "Não é possível calcular a raiz de número negativo", _
                         "Informe um número positivo", _
                         "Validação de Operação"
        Else
            Let ValorInformado = Sqr(CDbl(LabelTela.Caption))
            txtCalc.Text = txtCalc.Text & "Sqr(" & CDbl(LabelTela.Caption) & ") = " & ValorInformado & vbCrLf
            LabelTela.Caption = ""
            LimparTela = True
        End If
        Exit Sub
        
manipula:
        S_ErroBox "Por favor insira um valor", _
                      "Informe um valor valido...", _
                      "Validação de Operação"
End Sub

Private Sub CommandButtonSubtrair_Click()
         Let ValorInformado = ValorInformado - CDbl(LabelTela.Caption)
         Let Operacao = "-"
         txtCalc.Text = txtCalc.Text & LabelTela.Caption & Space(1) & Operacao & vbCrLf '& Space(1) & ValorAtual '& " = " & Space(1) & Resultado & vbCrLf
         LabelTela.Caption = ""
End Sub

Private Sub CommandCalculadora_Click()
          SToExit
End Sub

Private Sub CommandCalculadora_KeyPress(KeyAscii As Integer)
          If KeyAscii = vbKeyReturn Then SToExit
End Sub

Private Sub CommandCalculadora_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          CommandCalculadora.BackColor = RGB(255, 223, 85)
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
       If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        Select Case KeyCode
                 Case 48, 96 '0
                        CommandButtonDigito(9).Value = True
                        CommandButtonDigito(9).SetFocus
                 Case 49, 97 '1
                        CommandButtonDigito(6).Value = True
                        CommandButtonDigito(6).SetFocus
                 Case 50, 98 '2
                        CommandButtonDigito(7).Value = True
                        CommandButtonDigito(7).SetFocus
                 Case 51, 99 '3
                        CommandButtonDigito(8).Value = True
                        CommandButtonDigito(8).SetFocus
                 Case 52, 100 '4
                        CommandButtonDigito(3).Value = True
                        CommandButtonDigito(3).SetFocus
                 Case 53, 101 '5
                        CommandButtonDigito(4).Value = True
                        CommandButtonDigito(4).SetFocus
                 Case 54, 102 '6
                        CommandButtonDigito(5).Value = True
                        CommandButtonDigito(5).SetFocus
                 Case 55, 103 '7
                        CommandButtonDigito(0).Value = True
                        CommandButtonDigito(0).SetFocus
                 Case 56, 104 '8
                        CommandButtonDigito(1).Value = True
                        CommandButtonDigito(1).SetFocus
                 Case 57, 105 '9
                        CommandButtonDigito(2).Value = True
                        CommandButtonDigito(2).SetFocus
                 Case 106 '*
                        CommandButtonMultiplicar.Value = True
                        CommandButtonMultiplicar.SetFocus
                 Case 107 '+
                        CommandButtonAdicao.Value = True
                        CommandButtonAdicao.SetFocus
                 Case 109 '-
                        CommandButtonSubtrair.Value = True
                        CommandButtonSubtrair.SetFocus
                 Case 111 '/
                        CommandButtonDividir.Value = True
                        CommandButtonDividir.SetFocus
                 Case 110 '.
                         CommandButtonPonto.Value = True
                         CommandButtonPonto.SetFocus
                 Case 67 'C
                        CommandButtonLimpar.Value = True
                        CommandButtonLimpar.SetFocus
                 Case 17
                        CommandButtonIgual.Value = True
                        CommandButtonIgual.SetFocus
                 Case 8
                         LabelTela.Caption = vbNullString
        End Select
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

Private Sub Form_Load()
           S_Message "Acionando Janela de Registro..."
                    S_CenterFormsSon HBSLoc, Me, 800
                    S_Windows Me, "Calculadora.", "Calculadora com resolução de calculo.", False, False
                    Show
           
           Let ValorAtual = 0

           S_EndOFMessage
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
          Dim CountFor As Integer
          
          For CountFor = 0 To CommandButtonDigito.Count - 1
               CommandButtonDigito(CountFor).BackColor = RGB(192, 223, 239)
          Next
End Sub
