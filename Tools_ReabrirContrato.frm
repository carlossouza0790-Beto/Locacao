VERSION 5.00
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsReabrirContrato 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Reabrir Contrato"
   ClientHeight    =   8370
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14370
   Icon            =   "Tools_ReabrirContrato.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8370
   ScaleWidth      =   14370
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   8295
      Left            =   0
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
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   5160
         MaxLength       =   100
         TabIndex        =   2
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   8415
      End
      Begin VB.TextBox txtContrato 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         DataField       =   "Cnpj"
         DataSource      =   "datCliente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   1
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   3255
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   1
         Left            =   7800
         TabIndex        =   3
         ToolTipText     =   "Sair"
         Top             =   5280
         Width           =   2655
         _ExtentX        =   4683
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
         Picture         =   "Tools_ReabrirContrato.frx":3AFA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   2
         Left            =   3240
         TabIndex        =   4
         ToolTipText     =   "Reabrir Contrato"
         Top             =   5160
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   1931
         Caption         =   "Reabrir Contrato   "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tools_ReabrirContrato.frx":3CEE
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
         Left            =   1440
         TabIndex        =   6
         Top             =   960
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
         TabIndex        =   5
         Top             =   960
         Width           =   1575
      End
   End
   Begin VB.Line Line3 
      X1              =   2520
      X2              =   2520
      Y1              =   120
      Y2              =   0
   End
End
Attribute VB_Name = "ToolsReabrirContrato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstDadosContrato As New ADODB.Recordset
Dim cmdDadosContrato As New ADODB.Command

Private Sub SToExit()
        Unload Me
End Sub
Private Sub SToNew()
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtContrato.SetFocus
End Sub
Private Sub SToReabrirContrato()
        On Error GoTo errGoSToReabrirContrato

        Dim Flag As Boolean
        Dim MessageNow As String
        If txtContrato.Text = "" Then Exit Sub
        If Not FReabrirContrato("Contrato") Then Exit Sub
                        
        If MsgBox("Deseja realmente Reabrir esse Contrato?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Liberação...") = vbNo Then GoTo errGoSToReabrirContrato
            
            
         CnnConexao.Execute "update Vendas_Orcamentos set " & _
                            " Situacao = 'LOCAÇÃO' ," & _
                            " DataEncerramento = null " & _
                            " Where Contrato = '" & txtContrato.Text & "'" & _
                            " and SubContrato = '01'"
            
         CnnConexao.Execute "update Vendas_Orcamentos set " & _
                            " Situacao = 'RENOVAÇÃO'," & _
                            " DataEncerramento = null " & _
                            " Where Contrato = '" & txtContrato.Text & "'" & _
                            " and SubContrato <> '01'"
            
         MsgBox "Contrato reaberto com Sucesso.", vbExclamation, "Consistênci de Dados"
         SToNew

errGoSToReabrirContrato:
            S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub Form_Load()
        On Error GoTo errLoad
    S_Message "Janela da Eventos - Liberar Patrimônio"
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  Show
                  Me.Top = 80
                  txtContrato.SetFocus
        
        S_EndOFMessage
errLoad:
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
         Select Case Index
                   Case 1: SToExit
                   Case 2: SToReabrirContrato
         End Select
End Sub

Private Sub txtContrato_GotFocus()
        With txtContrato
             .SelLength = Len(.Text)
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtContrato.Text <> "" Then
                 txtContrato.Text = F_Zero(txtContrato.Text, 5)
                 If FReabrirContrato("Contrato") Then mcroundbuttonMenu(2).SetFocus
            End If
        End If
End Sub

Private Function FReabrirContrato(aField As String) As Boolean
On Error GoTo ErroReabrirContrato
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Contrato"
                    If Trim(txtContrato.Text) = vbNullString Then
                          S_ErroBox "O Contrato não foi informado", _
                                    "Informe um codigo de um Contrato cadastrado.", _
                                    "Validações de Campos"
                          Flag = False
                    End If
                    Set cmdDadosContrato.ActiveConnection = CnnConexao
                        cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
                    Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
                    With rstDadosContrato
                         If .RecordCount > 0 Then
                            If !Situacao <> "ENCERRADO" Then
                                S_ErroBox "Contrato NÃO encerrado.", _
                                          "Informe um contrato ENCERRADO.", _
                                          "Consistência de Dados"
                                Exit Function
                             End If
                             txtCliente.Text = IIf(!Cliente = "", vbNullString, !Cliente)
                         Else
                             Flag = False
                         End If
                    End With
                     
        End Select
        If Not Flag Then
           Select Case aField
                  Case "Contrato": txtContrato.SetFocus
           End Select
        End If
        FReabrirContrato = Flag
ErroReabrirContrato:

End Function



