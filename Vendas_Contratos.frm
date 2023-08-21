VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form VendasContratos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Contratos"
   ClientHeight    =   6840
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9975
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   9975
   Begin VB.Frame FrameUnidadeDeMedidas 
      Height          =   5415
      Index           =   0
      Left            =   60
      TabIndex        =   15
      Top             =   960
      Width           =   8895
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Left            =   8400
         MaskColor       =   &H0000C0C0&
         Picture         =   "Vendas_Contratos.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton ButtonCommPath 
         Appearance      =   0  'Flat
         BackColor       =   &H0000C0C0&
         Height          =   300
         Left            =   8400
         MaskColor       =   &H0000C0C0&
         Picture         =   "Vendas_Contratos.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   960
         Width           =   375
      End
      Begin RichTextLib.RichTextBox RichTextBoxContrato 
         Height          =   3975
         Left            =   90
         TabIndex        =   3
         ToolTipText     =   "Visualizador de Contratos"
         Top             =   1320
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   7011
         _Version        =   393217
         ReadOnly        =   -1  'True
         ScrollBars      =   2
         DisableNoScroll =   -1  'True
         TextRTF         =   $"Vendas_Contratos.frx":39F4
      End
      Begin VB.TextBox vrtIDContrato 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0F0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1410
         Locked          =   -1  'True
         MaxLength       =   6
         TabIndex        =   0
         ToolTipText     =   "Código següêncial automático."
         Top             =   240
         Width           =   1095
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
         Left            =   3480
         MaxLength       =   20
         TabIndex        =   17
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   16
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtNome 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1410
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Informe o nome que dará ao contrato."
         Top             =   600
         Width           =   6975
      End
      Begin VB.TextBox txtLocalizacao 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1410
         MaxLength       =   100
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         ToolTipText     =   "Informe o arquivo que deseja utilizar para o seu contrato.  Utilize arquivo rtf e doc."
         Top             =   960
         Width           =   6975
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   435
         TabIndex        =   20
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   270
         Width           =   825
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8160
         Picture         =   "Vendas_Contratos.frx":3AA4
         Top             =   80
         Width           =   480
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   2
         Left            =   660
         TabIndex        =   19
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   630
         Width           =   600
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Localização:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   18
         ToolTipText     =   "Descrição por extenso da UnidadeDeMedidas..."
         Top             =   990
         Width           =   1140
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   9000
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   4
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   5
         ToolTipText     =   "Ir para o próximo cliente."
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
         Picture         =   "Vendas_Contratos.frx":436E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   6
         ToolTipText     =   "Ir para a último cliente."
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
         Picture         =   "Vendas_Contratos.frx":4FC0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   7
         ToolTipText     =   "Relatórios"
         Top             =   1200
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":5C12
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   8
         ToolTipText     =   "Pesquisa"
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":B834
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "Exclusão do cliente."
         Top             =   2880
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":C686
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   10
         ToolTipText     =   "Gravar ou Alterar um Cliente."
         Top             =   3480
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":E7C0
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   11
         ToolTipText     =   "Incluir uma novo Cliente."
         Top             =   4200
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":EC12
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   12
         ToolTipText     =   "Ir para a primeiro cliente."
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
         Picture         =   "Vendas_Contratos.frx":14EB8
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "Voltar para o cliente anterior."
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
         Picture         =   "Vendas_Contratos.frx":15B0A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Sair do cadastro de Cliente."
         Top             =   4800
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   1085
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
         Picture         =   "Vendas_Contratos.frx":1675C
         BackColor       =   14215660
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   9975
      _ExtentX        =   17595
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
      Picture         =   "Vendas_Contratos.frx":16BAE
   End
   Begin MSComDlg.CommonDialog CommonDialogConfig 
      Left            =   0
      Top             =   6480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   10440
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   23
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6480
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Vendas_Contratos.frx":19504
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   7800
      TabIndex        =   22
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6480
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
End
Attribute VB_Name = "VendasContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstContrato As New ADODB.Recordset
Dim SqlViewContrato As String

Dim lResearchTables As Boolean
Dim VersaoWin As String

Private Sub CommandButtonTable_Click()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_CadastroContrato|ID_Contrato/Nome|ID_Contrato/Nome|1|1"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToKeyPress()
          Select Case LCase(Screen.ActiveControl.Name)
                   Case "txtlocalizacao": ButtonCommPath.Value = True
          End Select
End Sub

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstContrato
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

Private Sub SToReport()
          S_Reports "rpVendasTabelaUnidadeDeMedida.rpt", "Vendas_TabelaContrato", cOpcaoDireta, IIf(Trim(vrtIDContrato.Text) = vbNullString, 0, vrtIDContrato.Text)
          S_EndOFMessage
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstContrato, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstContrato, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstContrato, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstContrato, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_TabelaContrato|ID_Contrato/Contrato|ID_Contrato/Contrato|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToExclude
        End If

        If Trim(vrtIDContrato.Text) = vbNullString Then
           S_ErroBox "Sem Unidade de Medida ativa...", "Para poder excluir é necessário que a Unidade de Medida esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir esta Unidade de Medida ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_TabelaContrato", vrtIDContrato.Text, "Contrato") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     Set rstContrato = CreateObject("ADODB.RecordSet")
                     Set rstContrato.ActiveConnection = CnnConexao
                     rstContrato.Open SqlViewContrato, , adOpenKeyset, adCmdTable
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If

GoSToExcluse:
        S_EndOFMessage
        Exit Sub

errGoSToExclude:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToExclude", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToSave()
        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FContrato("Nome") Then Exit Sub
                    If Not FContrato("Localizacao") Then Exit Sub

        S_Message "Gravando..."
                    With rstContrato
                           If Trim(vrtIDContrato.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Contrato=" & vrtIDContrato.Text, , adSearchBackward
                                If Not rstContrato.EOF Then
                                   If MsgBox("O contrato já foi cadastrado, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If

                            !ID_Empresa = EmpresaID
                            !Nome = IIf(Trim(txtNome.Text) = vbNullString, Null, txtNome.Text)
                            !Localizacao = IIf(Trim(txtLocalizacao.Text) = vbNullString, Null, txtLocalizacao.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        S_LockButton Me, False

GoSToSave:
        S_EndOFMessage
        Exit Sub

errGoSToSave:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToSave", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToNew()
        Dim Controles As Control

        If IniToEnvironmentTratamentoDeErros Then
           ''on error GoTo 0
        Else
           ''on error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        txtNome.SetFocus

        S_LockButton Me, False
        S_ShotCutKeyBaseboard rstContrato.AbsolutePosition, rstContrato.RecordCount, Me

        S_EndOFMessage
        Exit Sub

errGoSToNew:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToNew", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Sub SToLoad()
           If IniToEnvironmentTratamentoDeErros Then
              ''on error GoTo 0
           Else
               ''on error GoTo errGoSToLoad
           End If

        SToNew

        With rstContrato
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          vrtIDContrato.Text = !ID_Contrato
                          txtNome.Text = IIf(IsNull(!Nome), vbNullString, !Nome)
                          txtLocalizacao.Text = IIf(IsNull(!Localizacao), vbNullString, !Localizacao)
                          If IsNull(!DataCadastro) Then !DataCadastro = Date

                          S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
        End With

GoSToLoad:
        S_EndOFMessage
        Exit Sub

errGoSToLoad:
        S_EndOFMessage
        Select Case F_Err(Err.Number, "SToLoad", Me.Name)
                 Case cErrResumeNext: Resume Next
                 Case cErrResume: Resume
                 Case cErrExit: Exit Sub
                 Case cErrEnd: End
                 Case Else
                        Resume Next
        End Select
End Sub

Private Function FContrato(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Nome"
                    If Trim(txtNome.Text) = vbNullString Then
                       S_ErroBox "Não foi informado o nome para contrato.", _
                                 "É necessário que o contrato tenha um nome.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
               Case "Localizacao"
                    If Trim(txtLocalizacao.Text) = vbNullString Then
                       S_ErroBox "Não foi informado a localização do contrato.", _
                                 "É necessário informa a localização exata do arquivo do contrato.", _
                                 "Validação de Campo."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "Nome": txtNome.SetFocus
                  Case "Localizacao": txtLocalizacao.SetFocus
           End Select
        End If

        FContrato = Flag
        S_EndOFMessage
End Function

Private Sub ComboSimNao_GotFocus()
       ' If IniToShowListCombo Then SendKeys "%{DOWN}"
End Sub

Private Sub ComboSimNao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub ButtonCommPath_Click()
        With CommonDialogConfig
               .DialogTitle = "Informe onde se localiza o arquivo que será o seu contrato."
               .InitDir = App.Path
               .FileName = "*.RTF; *.TXT"
               .Action = 2
            
                If Not .CancelError Then
                   txtLocalizacao.Text = .FileName
               End If
      End With
End Sub

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
                  Case vbKeyF3: SToKeyPress
                  Case vbKeyF4: SToReport
                  Case vbKeyF5: SToSearch
                  Case vbKeyF6: SToExclude
                  Case vbKeyF7: SToSave
                  Case vbKeyF8: SToNew
                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           '''on error GoTo 0
        Else
           '''on error GoTo errGoForm_Load
        End If

        S_Message "Janela do Cadastro de Contratos..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
                  Me.Caption = VersaoWin
                  S_Windows Me, "Cadastro de Contratos", "Contrato", False, False
                  vrtIDContrato.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_CadastroContrato") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewContrato = "Select * " & _
                                        "From Vendas_CadastroContrato " & _
                                        "Where (((Vendas_CadastroContrato.FlagExclusao)=False) and ((Vendas_CadastroContrato.ID_Empresa)=" & EmpresaID & "))"

        S_Message "Abrindo banco de dados..."
                  Set rstContrato = CreateObject("ADODB.RecordSet")
                  Set rstContrato.ActiveConnection = CnnConexao
                  rstContrato.Open SqlViewContrato, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  S_ShotCutKeyBaseboard rstContrato.AbsolutePosition, rstContrato.RecordCount, Me

        S_Message "Posicionamento de registro..."
                  SPosicionamento

        S_EndOFMessage
        Exit Sub

GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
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

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        ''on error Resume Next

        rstContrato.Close
        Set rstContrato = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub mcroundbuttonMenu_Click(Index As Integer)
        Dim CountForButton As Integer
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 9: SToExit
               Case 8: SToNew
               Case 7: SToSave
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
        S_Message "Ativando auto busca pelo ID do Contrato..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstContrato
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Contrato=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtLocalizacao_Change()
        Dim TipoDoArquivo As Integer
        
        S_LockButton Me, True
        With txtLocalizacao
            If Trim(.Text) <> vbNullString Then
               If Dir$(.Text) <> vbNullString Then
                  If InStrRev(.Text, ".txt") > 0 Then
                     Let TipoDoArquivo = rtfText
                  ElseIf InStrRev(.Text, ".rtf") > 0 Then
                         Let TipoDoArquivo = rtfRTF
                  Else
                      S_ErroBox "Tipo do arquivo invalido...", _
                                "Verifique se este arquivo esta na padrão TXT ou RTF.", _
                                "Validação de Arquivo"
                      Exit Sub
                  End If
                  RichTextBoxContrato.LoadFile .Text, TipoDoArquivo
               End If
            Else
            RichTextBoxContrato.FileName = vbNullString
            End If
        End With
End Sub

Private Sub txtLocalizacao_GotFocus()
        With txtLocalizacao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtLocalizacao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FContrato("Localizacao") Then
               If IniRegisterFieldLast Then SToSave
            End If
        End If
End Sub

Private Sub txtLocalizacao_LostFocus()
        txtLocalizacao.BackColor = IniColorLostFocus
End Sub

Private Sub txtNome_Change()
        Me.Caption = VersaoWin & "  " & txtNome.Text
        S_LockButton Me, True
End Sub

Private Sub txtNome_GotFocus()
        With txtNome
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FContrato("Nome") Then txtLocalizacao.SetFocus
        End If
End Sub

Private Sub txtNome_LostFocus()
        txtNome.BackColor = IniColorLostFocus
End Sub



