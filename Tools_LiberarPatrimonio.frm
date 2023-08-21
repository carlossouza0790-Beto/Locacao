VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsLiberarPatrimonio 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Liberar Patrimônio"
   ClientHeight    =   7845
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14280
   Icon            =   "Tools_LiberarPatrimonio.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7845
   ScaleWidth      =   14280
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   8295
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   14295
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   5160
         MaxLength       =   100
         TabIndex        =   8
         ToolTipText     =   "Numero do Contrato"
         Top             =   2880
         Width           =   8415
      End
      Begin VB.TextBox txtContrato 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   7
         ToolTipText     =   "Numero do Contrato"
         Top             =   2880
         Width           =   3255
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   5160
         MaxLength       =   100
         TabIndex        =   5
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   8415
      End
      Begin VB.TextBox txtPatrimonio 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   1
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   3255
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   1
         Left            =   7920
         TabIndex        =   2
         ToolTipText     =   "Sair "
         Top             =   4560
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1931
         Caption         =   "        Sair        "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tools_LiberarPatrimonio.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   2
         Left            =   3840
         TabIndex        =   3
         ToolTipText     =   "Liberar Patrimonio"
         Top             =   4560
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1931
         Caption         =   "Liberar Patrimônio"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tools_LiberarPatrimonio.frx":3CEE
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   480
         Index           =   2
         Left            =   1800
         TabIndex        =   10
         Top             =   2400
         Width           =   1980
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   480
         Index           =   1
         Left            =   5160
         TabIndex        =   9
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   480
         Index           =   0
         Left            =   5160
         TabIndex        =   6
         Top             =   960
         Width           =   2205
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimônio"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   480
         Index           =   11
         Left            =   1800
         TabIndex        =   4
         Top             =   960
         Width           =   2505
      End
   End
End
Attribute VB_Name = "ToolsLiberarPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim IDPatrimonio As Long
Dim rstPatrimonio As New ADODB.Recordset
Dim cmdPatrimonio As New ADODB.Command


Private Sub SToExit()
        Unload Me
End Sub
Private Sub SToNew()
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        IDPatrimonio = 0
        txtPatrimonio.SetFocus
End Sub
Private Sub SToLiberarPatrimonio()
        On Error GoTo errGoSToLiberarPatrimonio

        Dim Flag As Boolean
        Dim MessageNow As String
        
        If Trim(IDPatrimonio) = 0 Then
           S_ErroBox "Informe o Patrimonio a ser liberado ...", _
                     "Para poder liberar o patrimonio informe um codigo existente.", _
                     "Liberação cancelada..."
           GoTo errGoSToLiberarPatrimonio
        End If
        If Not FPatrimonio("Patrimonio") Then Exit Sub
                        
        If MsgBox("Deseja realmente liberar este Patrimônio?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Liberação...") = vbNo Then GoTo errGoSToLiberarPatrimonio
            
            
         CnnConexao.Execute "update Vendas_CadastroProdutosPatrimonio set " & _
                            " ID_Cliente = 0," & _
                            " ID_Obra = 0, " & _
                            " ID_Pedido = 0, " & _
                            " Contrato = Null" & _
                            " Where ID_Patrimonio = " & IDPatrimonio
            
         MsgBox "Patrimônio liberado com Sucesso.", vbExclamation, "Consistênci de Dados"
         SToNew

errGoSToLiberarPatrimonio:
            S_EndOFMessage
            Exit Sub

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errLoad
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Show
        Me.Top = 80
        txtPatrimonio.SetFocus
        
        S_EndOFMessage

errLoad:
          Exit Sub
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
                Case 1: SToExit
                Case 2: SToLiberarPatrimonio
         End Select
End Sub

Private Sub txtPatrimonio_GotFocus()
        With txtPatrimonio
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPatrimonio_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FPatrimonio("Patrimonio") Then
            End If
        End If
End Sub

Private Function FPatrimonio(aField As String) As Boolean
 On Error Resume Next
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Patrimonio"
                    If Trim(txtPatrimonio.Text) = vbNullString Then
                          S_ErroBox "O Patrimonio não foi informado", _
                                    "Informe um codigo de um patrimonio cadastrado.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
                    Set cmdPatrimonio.ActiveConnection = CnnConexao
                         cmdPatrimonio.CommandText = "SPVendas_ReturnPatrimonioSubstituicao"
                    Set rstPatrimonio = cmdPatrimonio.Execute(, txtPatrimonio.Text, adCmdStoredProc)
                    With rstPatrimonio
                            If rstPatrimonio.RecordCount > 0 Then
                                    txtDescricao = rstPatrimonio!DescricaoResumida
                                    IDPatrimonio = rstPatrimonio!ID_Patrimonio
                                    If !Cliente <> "" Then txtCliente.Text = IIf(!Cliente = Null, vbNullString, !Cliente)
                                    If !Contrato <> "" Then txtContrato.Text = IIf(!Contrato = Null, vbNullString, !Contrato)
                            Else
                                 S_ErroBox "O Patrimonio não encontrado", _
                                            "Informe um codigo de um patrimonio cadastrado.", _
                                            "Validações de Campos"
                                  Flag = False
                            End If
                    End With
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Patrimonio": txtPatrimonio.SetFocus
           End Select
        End If
        FPatrimonio = Flag
End Function


