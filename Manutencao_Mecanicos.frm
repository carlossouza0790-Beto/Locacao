VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form Cadastro_Mecanico 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Mecânicos"
   ClientHeight    =   7485
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12015
   Icon            =   "Manutencao_Mecanicos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7485
   ScaleWidth      =   12015
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameRepresentante 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808000&
      Height          =   5535
      Index           =   0
      Left            =   120
      TabIndex        =   13
      Top             =   960
      Width           =   10215
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   100
         TabIndex        =   27
         Top             =   360
         Width           =   7935
      End
      Begin VB.TextBox txtTelefone 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   25
         Top             =   2280
         Width           =   2295
      End
      Begin VB.TextBox txtObservacao 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   900
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   23
         Top             =   2880
         Width           =   7935
      End
      Begin VB.TextBox txtValorHora 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   21
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txtApelido 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   40
         TabIndex        =   17
         Top             =   840
         Width           =   7935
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
         Left            =   0
         MaxLength       =   20
         TabIndex        =   16
         Top             =   4440
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtIDMecanico 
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
         TabIndex        =   15
         Top             =   2640
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox txtCustoHora 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   14
         Top             =   1320
         Width           =   2295
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone:"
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
         Left            =   240
         TabIndex        =   26
         Top             =   2280
         Width           =   945
      End
      Begin VB.Label LabelRepresentante 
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
         Index           =   3
         Left            =   120
         TabIndex        =   24
         Top             =   2880
         Width           =   1260
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Hora:"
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
         Left            =   240
         TabIndex        =   22
         Top             =   1800
         Width           =   1230
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Apelido:"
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
         Left            =   555
         TabIndex        =   20
         Top             =   840
         Width           =   795
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Custo Hora:"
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
         Left            =   165
         TabIndex        =   19
         Top             =   1320
         Width           =   1185
      End
      Begin VB.Label LabelRepresentante 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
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
         Left            =   720
         TabIndex        =   18
         Top             =   360
         Width           =   630
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   1335
      TabIndex        =   0
      Top             =   960
      Width           =   1335
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   750
         TabIndex        =   1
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
         Picture         =   "Manutencao_Mecanicos.frx":030A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   750
         TabIndex        =   2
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
         Picture         =   "Manutencao_Mecanicos.frx":04E2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   3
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
         Picture         =   "Manutencao_Mecanicos.frx":06EB
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   4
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
         Picture         =   "Manutencao_Mecanicos.frx":08E8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   5
         ToolTipText     =   "Exclusão do Fornecedor."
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
         Picture         =   "Manutencao_Mecanicos.frx":0AF1
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   6
         ToolTipText     =   "Gravar ou Alterar um Fornecedor."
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
         Picture         =   "Manutencao_Mecanicos.frx":0CD8
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Incluir um novo Cliente."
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
         Picture         =   "Manutencao_Mecanicos.frx":0E63
         BackColor       =   14215660
         ForeColor       =   4210752
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   8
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
         Picture         =   "Manutencao_Mecanicos.frx":0FFD
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   9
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
         Picture         =   "Manutencao_Mecanicos.frx":1209
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Sair do cadastro de Fornecedores"
         Top             =   4800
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
         Picture         =   "Manutencao_Mecanicos.frx":13E3
         BackColor       =   14215660
         ForeColor       =   4210752
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   1614
      BackColor       =   14737632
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColorDescription=   4210752
      Picture         =   "Manutencao_Mecanicos.frx":15D7
   End
   Begin mccommandv102.mcroundbutton McroundbuttonRodape 
      Height          =   495
      Left            =   10080
      TabIndex        =   12
      Top             =   6840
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
      Picture         =   "Manutencao_Mecanicos.frx":15F3
      BackColor       =   16761024
      ForeColor       =   16764879
   End
   Begin VB.Image Image1 
      Height          =   315
      Left            =   0
      Picture         =   "Manutencao_Mecanicos.frx":17DC
      Top             =   6840
      Width           =   5700
   End
End
Attribute VB_Name = "Cadastro_Mecanico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstMecanico As New ADODB.Recordset

Private Function S_Senha()
        S_Message "Definição da senha"
                  mcroundbuttonMenu(0).Enabled = F_Password(IDUsuario, "MEC_MOVEFIRST")
                  mcroundbuttonMenu(1).Enabled = F_Password(IDUsuario, "MEC_MOVEFIRST")
                  mcroundbuttonMenu(2).Enabled = F_Password(IDUsuario, "MEC_MOVEFIRST")
                  mcroundbuttonMenu(3).Enabled = F_Password(IDUsuario, "MEC_MOVEFIRST")
                  mcroundbuttonMenu(4).Enabled = F_Password(IDUsuario, "MEC_REPORT")
                  mcroundbuttonMenu(5).Enabled = F_Password(IDUsuario, "MEC_SEARCH")
                  mcroundbuttonMenu(6).Enabled = F_Password(IDUsuario, "MEC_EXCLUDE")
                  mcroundbuttonMenu(7).Enabled = F_Password(IDUsuario, "MEC_SAVE")
                  mcroundbuttonMenu(8).Enabled = F_Password(IDUsuario, "MEC_NEW")

End Function
Private Sub LockButton(argFlag)
        'mcroundbuttonMenu(6).Enabled = argFlag
        'mcroundbuttonMenu(7).Enabled = argFlag
        'S_Senha
End Sub

Private Sub SOpenTable(argView As String, argFlag As Boolean)
          If argFlag Then rstMecanico.Close
          Set rstMecanico = CreateObject("ADODB.RecordSet")
          Set rstMecanico.ActiveConnection = CnnConexao
              rstMecanico.Open argView, , adOpenKeyset, adCmdTable
End Sub

Private Sub SToReport()
        With ToolsReport
            .PassVarWhoTable = "Mecanicos"
            .PassVarWhoOrder = "Codigo|Nome|Fantasia"
            .PassVarWhoTitule = "Relatório de Mecanicos"
            .PassVarWhoCheck = "Selecione aqui todos os Mecanicos"
            .PassVarWhoSql = "Pesquisa_Mecanicos"
            .PassVarWhoFlag = False
            .PassVarWhoID = "ID_Mecanico"
            .Show
        End With
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstMecanico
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

Private Function FMecanicos(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
        
        Select Case aField
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                        S_ErroBox "Campo Vazio...", _
                                 "O campo Nome não pode ficar vazio...", _
                                 "Validação de Campos."
                        Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case aField
                  Case "Nome": txtNome.SetFocus
           End Select
        End If
        FMecanicos = Flag
End Function

Private Sub SToLastRegister()
         If F_NavigateRegister(rstMecanico, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstMecanico, MOVE_NEXT, Me) Then SToLoad
End Sub
               
Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstMecanico, MOVE_PREVIOUS, Me) Then SToLoad
End Sub
               
Private Sub SToFirstRegister()
         If F_NavigateRegister(rstMecanico, MOVE_FIRST, Me) Then SToLoad
End Sub
               
Private Sub SToSearch()
        With ToolsSensitiveSearchCadastros
             .PassVarWhoParameters = "Cadastro_Mecanicos|ID_Mecanico/Apelido/Nome|ID_Mecanico/Apelido/Nome|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
              .PassVarWhoSql = "Pesquisa_Mecanicos"
             .Show
        End With
        
        S_EndOFMessage
End Sub


Private Sub SToExclude()
       
        On Error GoTo errGoSToExclude
        If Trim(txtIDMecanico.Text) = vbNullString Then
           S_ErroBox "Sem Mecânico ativo...", _
                    "Para poder excluir é necessário que o Mecânico esteja ativo em tela.", _
                    "Exclusão cancelada..."
           S_EndOFMessage
           Exit Sub
        End If
                    
        If MsgBox("Deseja realmente Excluir este Mecânico?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Exclusão...") = vbNo Then Exit Sub
                    
        S_Message "Excluindo registro..."
        If F_ExcludeRegister("Cadastro_Mecanicos", txtIDMecanico.Text, "Mecanico") Then
           MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
        Else
           MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
        End If
        SOpenTable SqlView, True
        SToNew

errGoSToExclude:
        S_EndOFMessage
End Sub

Private Sub SToSave(argFlag As Boolean)
       
        On Error GoTo GoSToSave

        S_Message "Consistindo dos dados para gravação..."
                If Not FMecanicos("Nome") Then Exit Sub
                        
        S_Message "Gravando..."
        With rstMecanico
                If Trim(txtIDMecanico.Text) = vbNullString Then
                   .AddNew
                Else
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "ID_Mecanico=" & txtIDMecanico.Text
                    If Not .EOF Then
                       If MsgBox("Mecanico já existe. Deseja altera-lo?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                    Else
                        .AddNew
                    End If
                End If
                !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                !Apelido = IIf(Trim(txtApelido.Text) = vbNullString, Null, txtApelido.Text)
                !CustoHora = IIf(Trim(txtCustoHora.Text) = vbNullString, 0, CDbl(txtCustoHora.Text))
                !ValorHora = IIf(Trim(txtValorHora.Text) = vbNullString, 0, CDbl(txtValorHora.Text))
                !Telefone = IIf(Trim(txtTelefone.Text) = vbNullString, Null, txtTelefone.Text)
                !Observacao = IIf(Trim(txtObservacao.Text) = vbNullString, Null, txtObservacao.Text)
                If IsNull(!DataCadastro) Then !DataCadastro = Date
                .Update
                txtIDMecanico.Text = !ID_Mecanico
                MsgBox "Registro Atualizado com Sucesso!", vbExclamation + vbOKOnly, "Atualização de Dados"
                If Not argFlag Then SPosicionamento
         End With

GoSToSave:
        S_EndOFMessage
End Sub

Private Sub SToNew()
       
        On Error GoTo errGoSToNew
        
        Dim Controles As Control
        For Each Controles In Me.Controls
            If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
        Next
        txtValorHora.Text = "0,00"
        txtCustoHora.Text = "0,00"
        
        txtNome.SetFocus
        S_ShotCutKeyBaseboard rstMecanico.AbsolutePosition, rstMecanico.RecordCount, Me
        
errGoSToNew:
        S_EndOFMessage
End Sub

Private Sub SToLoad()
         
        On Error GoTo errGoSToLoad

        SToNew
                    
        With rstMecanico
               If .BOF Or .EOF Then
                   S_ErroBox "Arquivo Vazio...", _
                            "A Tabela de Mecanicos está vazio.  Utilize a opção incluir.", _
                            "Navegação em Arquivo..."
                   S_EndOFMessage
                   Exit Sub
                End If
        
                txtIDMecanico.Text = rstMecanico!ID_Mecanico
                If Not IsNull(!Nome) Then txtNome.Text = !Nome
                If Not IsNull(!Apelido) Then txtApelido.Text = !Apelido
                If Not IsNull(!CustoHora) Then txtCustoHora.Text = Format(!CustoHora, cMaskCurrency)
                If Not IsNull(!ValorHora) Then txtValorHora.Text = Format(!ValorHora, cMaskCurrency)
                If Not IsNull(!Telefone) Then txtTelefone.Text = !Telefone
                If Not IsNull(!Observacao) Then txtObservacao.Text = !Observacao
                S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With
        txtNome.SetFocus

errGoSToLoad:
        S_EndOFMessage
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = McroundbuttonRodape.ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
            Select Case KeyCode
                   Case vbKeyF4: SToReport
                   Case vbKeyF5: SToSearch
                   Case vbKeyF6: SToExclude
                   Case vbKeyF7: SToSave False
                   Case vbKeyF8: SToNew
                   Case vbKeyHome: SToNextRegister
                   Case vbKeyEnd:   SToPreviousRegister
                   Case vbKeyPageUp:  SToFirstRegister
                   Case vbKeyPageDown: SToLastRegister
                   Case vbKeyEscape: SToExit
             End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
                  
        S_Message "Acionando Janela de Mecanicos..."
                  Let VersaoWin = "V1.0.0.0 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Mecanicos.", "Mecanico", False, True
                  Show
        
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Cadastro_Mecanicos") Then GoTo GoF_ResearchTables
                  
        S_Message "Estabelecendo conexão com o servidor de dados..."
                  Let SqlView = "Select * From Cadastro_Mecanicos " & _
                                " Where Cadastro_Mecanicos.FlagExclusao=False " & _
                                " Order By Cadastro_Mecanicos.Nome"
                                             
        S_Message "Abrindo o arquivo de Cadastro_Mecanicos..."
                  Set rstMecanico = CreateObject("ADODB.RecordSet")
                  Set rstMecanico.ActiveConnection = CnnConexao
                      rstMecanico.Open SqlView, , adOpenKeyset, adCmdTable
                  
        S_Message "Configuração local..."
                  S_ShotCutKeyBaseboard rstMecanico.AbsolutePosition, rstMecanico.RecordCount, Me
                  
        S_Message "Posicionamento de registro..."
                  SPosicionamento
        
        'S_Senha
        txtNome.SetFocus
errGoForm_Load:
        S_EndOFMessage
        Exit Sub
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
        rstMecanico.Close
        Set rstMecanico = Nothing
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave False
               Case 6: SToExclude
               Case 5: SToSearch
               Case 4: SToReport
               Case 3: SToLastRegister
               Case 2: SToNextRegister
               Case 1: SToPreviousRegister
               Case 0: SToFirstRegister
        End Select
End Sub

Private Sub mcroundbuttonMenu_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = mcroundbuttonMenu(Index).ToolTipText
End Sub


Private Sub txtAutomatico_Change()
        If Trim(txtAutomatico.Text) <> vbNullString Then
            With rstMecanico
                   If .RecordCount > 0 Then .MoveFirst
                   .Find "ID_Mecanico=" & txtAutomatico.Text
                   If Not .EOF Then SToLoad
            End With
        End If
                    
        S_EndOFMessage
End Sub

Private Sub txtCustoHora_GotFocus()
        With txtCustoHora
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCustoHora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtCustoHora.Text = "" Then txtCustoHora.Text = 0
              txtCustoHora.Text = Format(txtCustoHora.Text, cMaskCurrency)
              txtValorHora.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCustoHora_LostFocus()
        If txtCustoHora.Text = "" Then txtCustoHora.Text = 0
        txtCustoHora.BackColor = IniColorLostFocus
End Sub

Private Sub txtApelido_GotFocus()
        txtApelido.SelLength = txtApelido.MaxLength
        txtApelido.BackColor = IniColorGoFocus
End Sub

Private Sub txtApelido_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then txtCustoHora.SetFocus
End Sub

Private Sub txtApelido_LostFocus()
        txtApelido.BackColor = IniColorLostFocus
End Sub


Private Sub txtNome_Change()
        Me.Caption = VersaoWin & txtNome.Text
End Sub

Private Sub txtNome_GotFocus()
        txtNome.SelLength = txtNome.MaxLength
        txtNome.BackColor = IniColorGoFocus
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FMecanicos("Nome") Then
              If Trim(txtIDMecanico.Text) = vbNullString Then
                 S_Message "Procurando pelo nome..."
                          With rstMecanico
                                 If .RecordCount > 0 Then .MoveFirst
                                 .Find "Nome='" & txtNome.Text & "'"
                                 If Not .EOF Then SToLoad
                                    
                          End With
                 S_EndOFMessage
              End If
              txtApelido.SetFocus
           End If
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
        If Trim(txtApelido.Text) = vbNullString Then txtApelido.Text = Left$(txtNome.Text, InStr(1, txtNome.Text, " "))
End Sub

Private Sub txtObservacao_GotFocus()
        txtObservacao.SelLength = txtObservacao.MaxLength
        txtObservacao.BackColor = IniColorGoFocus
End Sub

Private Sub txtObservacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave True
End Sub

Private Sub txtObservacao_LostFocus()
        txtObservacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtTelefone_GotFocus()
        With txtTelefone
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtTelefone_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then txtObservacao.SetFocus
End Sub

Private Sub txtTelefone_LostFocus()
        txtTelefone.BackColor = IniColorLostFocus
End Sub

Private Sub txtValorHora_GotFocus()
        With txtValorHora
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtValorHora_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
              If txtValorHora.Text = "" Then txtValorHora.Text = 0
              txtValorHora.Text = Format(txtValorHora.Text, cMaskCurrency)
              txtTelefone.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 48 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtValorHora_LostFocus()
        If txtValorHora.Text = "" Then txtValorHora.Text = 0
        txtValorHora.BackColor = IniColorLostFocus
End Sub
