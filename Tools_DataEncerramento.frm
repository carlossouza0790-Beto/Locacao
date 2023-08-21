VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsDataEncerramento 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Manutenção Contratos"
   ClientHeight    =   8265
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14400
   Icon            =   "Tools_DataEncerramento.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8265
   ScaleWidth      =   14400
   Begin VB.Frame Frame1 
      Height          =   8295
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14295
      Begin VB.TextBox txtDataEncerramento 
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
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   4
         ToolTipText     =   "Numero do Contrato"
         Top             =   3120
         Width           =   3255
      End
      Begin VB.TextBox txtObra 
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
         MaxLength       =   10
         TabIndex        =   3
         ToolTipText     =   "Numero do Contrato"
         Top             =   3120
         Width           =   8415
      End
      Begin VB.TextBox txtContrato 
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
         TabIndex        =   2
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   3255
      End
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
         MaxLength       =   10
         TabIndex        =   1
         ToolTipText     =   "Numero do Contrato"
         Top             =   1560
         Width           =   8415
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   1
         Left            =   11160
         TabIndex        =   5
         ToolTipText     =   "Sair"
         Top             =   5520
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
         Picture         =   "Tools_DataEncerramento.frx":27A2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   1095
         Index           =   2
         Left            =   8160
         TabIndex        =   6
         ToolTipText     =   "Atualização de Encerramento"
         Top             =   5520
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   1931
         Caption         =   "Atualizar Encerramento"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "Tools_DataEncerramento.frx":2996
         BackColor       =   14215660
         ForeColor       =   0
      End
      Begin MSMask.MaskEdBox MasNovaDataEncerramento 
         Height          =   540
         Left            =   1440
         TabIndex        =   12
         Top             =   5040
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   953
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nova Data "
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
         Index           =   3
         Left            =   1440
         TabIndex        =   11
         Top             =   4320
         Width           =   2490
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Enc."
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
         Left            =   1440
         TabIndex        =   10
         Top             =   2520
         Width           =   2130
      End
      Begin VB.Label LabelOrcamento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Obra"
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
         TabIndex        =   9
         Top             =   2520
         Width           =   1095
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
         TabIndex        =   8
         Top             =   960
         Width           =   1575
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
         TabIndex        =   7
         Top             =   960
         Width           =   1980
      End
   End
   Begin VB.Line Line3 
      X1              =   2520
      X2              =   2520
      Y1              =   120
      Y2              =   0
   End
End
Attribute VB_Name = "ToolsDataEncerramento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim IDPatrimonio As Long

Private Sub SToExit()
        Unload Me
End Sub
Private Sub SToNew()
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtObra.Text = vbNullString
        txtCliente.Text = vbNullString
        txtDataEncerramento.Text = vbNullString
        MasNovaDataEncerramento.Mask = vbNullString
        MasNovaDataEncerramento.Text = vbNullString
        MasNovaDataEncerramento.Mask = "##/##/####"
        txtContrato.SetFocus
End Sub
Private Sub SToAtualizarDataEncerramento()
        On Error GoTo errGoSToAtualizarDataEncerramento
        If txtObra.Text = "" Or txtCliente.Text = "" Then
           S_ErroBox "Faltam dados do contrato.", _
                     "Verifique o contrato informado.", _
                     "Consistência de Dados"
           Exit Sub
        End If

                        
        If MsgBox("Deseja realmente atualizar a Data de Encerramento?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
           "Pedido de Liberação...") = vbNo Then GoTo errGoSToAtualizarDataEncerramento
            
            
         CnnConexao.Execute "update Vendas_Orcamentos set " & _
                            " DataEncerramento = '" & MasNovaDataEncerramento.Text & "'" & _
                            " Where Contrato = '" & txtContrato.Text & "'"
            
         MsgBox "Contrato atualizado com Sucesso.", vbExclamation, "Consistência de Dados"
         SToNew

errGoSToAtualizarDataEncerramento:
            S_EndOFMessage
            Exit Sub

End Sub

Private Sub Form_Load()
        On Error GoTo errLoad
    S_Message "Janela da Eventos - Liberar Patrimônio"
        S_CenterFormsSon HBSLoc, Me, 800
        S_BackColor Me
        Show
        Me.Top = 120
        txtContrato.SetFocus
        
        S_EndOFMessage

errLoad:
          Exit Sub
End Sub


Private Sub MasNovaDataEncerramento_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           mcroundbuttonMenu(2).SetFocus
        End If
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Select Case Index
                   Case 1: SToExit
                   Case 2: SToAtualizarDataEncerramento
         End Select
End Sub


Private Sub txtContrato_GotFocus()
        With txtContrato
                 .SelLength = .MaxLength
                 .BackColor = IniColorGoFocus
          End With
End Sub

Private Sub txtContrato_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If txtContrato.Text = vbNullString Then
                   txtContrato.SetFocus
             
            Else
                   txtContrato.Text = F_Zero(txtContrato.Text, 5)
                   Dim rstDadosContrato As New ADODB.Recordset
                   Dim cmdDadosContrato As New ADODB.Command
                
                   Set cmdDadosContrato.ActiveConnection = CnnConexao
                       cmdDadosContrato.CommandText = "SPVendas_ReturnDadosContrato"
                   Set rstDadosContrato = cmdDadosContrato.Execute(, txtContrato.Text, adCmdStoredProc)
                   With rstDadosContrato
                       If .RecordCount = 0 Then
                              S_ErroBox "Contrato não encontrado.", _
                                        "Informe um contrato em vigência.", _
                                        "Consistência de Dados"
                       Else
                              If !Situacao <> "ENCERRADO" Then
                                  S_ErroBox "Esse Contrato não foi encerrado.", _
                                            "Informe um contrato já encerrado.", _
                                            "Consistência de Dados"
                                  Exit Sub
                              End If
                              txtCliente.Text = !Cliente
                              txtObra.Text = !Obra
                              txtDataEncerramento.Text = !DataEncerramento
                              MasNovaDataEncerramento.SetFocus
                       End If
                   End With
            End If
        End If
End Sub

Private Sub txtContrato_LostFocus()
         txtContrato.BackColor = IniColorLostFocus
End Sub

