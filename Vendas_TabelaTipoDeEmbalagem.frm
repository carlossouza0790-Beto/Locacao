VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form VendasTabelaTipoDeEmbalagem 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Tipo de Embalagem"
   ClientHeight    =   6870
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9960
   Icon            =   "Vendas_TabelaTipoDeEmbalagem.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6870
   ScaleWidth      =   9960
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   8880
      ScaleHeight     =   5415
      ScaleWidth      =   975
      TabIndex        =   11
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   12
         ToolTipText     =   "Ir para o próximo Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":0BC2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   13
         ToolTipText     =   "Ir para a último Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":1814
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   14
         ToolTipText     =   "Relatórios"
         Top             =   1200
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":2466
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   15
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":8088
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   16
         ToolTipText     =   "Exclusão do Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":8EDA
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   17
         ToolTipText     =   "Gravar ou Alterar um Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":B014
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Incluir uma novo Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":B466
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Ir para a primeiro Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":1170C
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Voltar para o Classificação Fiscal anterior."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":1235E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Sair do cadastro de Classificação Fiscal."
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
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":12FB0
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameTipoDeEmbalagem 
      Height          =   5415
      Index           =   0
      Left            =   60
      TabIndex        =   4
      Top             =   960
      Width           =   8775
      Begin VB.TextBox txtDescricaoCompleta 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2520
         MaxLength       =   50
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   960
         Width           =   6135
      End
      Begin VB.TextBox txtDescricaoResumida 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2520
         MaxLength       =   3
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         ToolTipText     =   "Informe a descrição mais completa, detalhada da Classificação oFiscal. (Tamanho 50 Posições)"
         Top             =   600
         Width           =   1215
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   0
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   8
         Top             =   1800
         Visible         =   0   'False
         Width           =   975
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
         Left            =   4080
         MaxLength       =   20
         TabIndex        =   7
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCodigo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00F0F0F0&
         Height          =   300
         Left            =   2520
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   3
         ToolTipText     =   "Informe o código da Classificação Fiscal."
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtIDTipoDeEmbalagem 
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
         Height          =   300
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   5
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewTipoDeEmbalagem 
         Height          =   3975
         Left            =   1440
         TabIndex        =   2
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1320
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   7011
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   14737632
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descricao Completa:"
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
         Left            =   555
         TabIndex        =   10
         ToolTipText     =   "Descrição por extenso da TipoDeEmbalagem..."
         Top             =   990
         Width           =   1890
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição Resumida:"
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
         Index           =   2
         Left            =   195
         TabIndex        =   9
         ToolTipText     =   "Descrição por extenso da TipoDeEmbalagem..."
         Top             =   630
         Width           =   2250
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   8160
         Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":13402
         Top             =   120
         Width           =   480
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   240
         Index           =   0
         Left            =   1740
         TabIndex        =   6
         ToolTipText     =   "Descrição por extenso da TipoDeEmbalagem..."
         Top             =   270
         Width           =   705
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   2064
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
      Picture         =   "Vendas_TabelaTipoDeEmbalagem.frx":13FC4
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   7800
      TabIndex        =   24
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
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   9960
      X2              =   0
      Y1              =   6480
      Y2              =   6480
   End
End
Attribute VB_Name = "VendasTabelaTipoDeEmbalagem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim rstTipoDeEmbalagem As New ADODB.Recordset
Dim SqlViewTipoDeEmbalagem As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiTipoDeEmbalagemID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next
        
          With rstTipoDeEmbalagem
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
          S_Reports "rptVendasTabelaTipoDeEmbalagem.rpt", "Vendas_TabelaTipoDeEmbalagem", cOpcaoDireta, IIf(Trim(txtIDTipoDeEmbalagem.Text) = vbNullString, 0, txtIDTipoDeEmbalagem.Text)
          S_EndOFMessage
End Sub

Private Sub SViewTipoDeEmbalagem()
        Dim Criterio As String

        Let Criterio = "ID_TipoDeEmbalagem=" & Trim(Mid((ListViewTipoDeEmbalagem.SelectedItem.Key), 4, Len(ListViewTipoDeEmbalagem.SelectedItem.Key) - 3))

        With rstTipoDeEmbalagem
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewTipoDeEmbalagem()
        S_Message "Carregando Consulta..."
                  Dim rstListViewTipoDeEmbalagem As New ADODB.Recordset
                  Dim cmdListViewTipoDeEmbalagem As New ADODB.Command

                  Set cmdListViewTipoDeEmbalagem.ActiveConnection = CnnConexao
                      cmdListViewTipoDeEmbalagem.CommandText = "SPVendas_ListViewTipoDeEmbalagem"
                  Set rstListViewTipoDeEmbalagem = cmdListViewTipoDeEmbalagem.Execute(, Array(EmpresaID), adCmdStoredProc)

        S_Message "Cria o cabecalho..."
                    With ListViewTipoDeEmbalagem
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 800, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição Resumida", 2700, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição Completa", 3000, lvwColumnLeft
                     End With

        S_Message "Carga de registro..."
                  With rstListViewTipoDeEmbalagem
                       S_ShotCutKeyBaseboard .AbsolutePosition, .RecordCount, Me
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiTipoDeEmbalagemID = ListViewTipoDeEmbalagem.ListItems.Add(, "ID" & Str(!ID_TipoDeEmbalagem), !ID_TipoDeEmbalagem)
                                   LiTipoDeEmbalagemID.SubItems(1) = F_Zero(CStr(IIf(IsNull(!ID_TipoDeEmbalagem), 0, !ID_TipoDeEmbalagem)), 4)
                                   LiTipoDeEmbalagemID.SubItems(2) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                   LiTipoDeEmbalagemID.SubItems(3) = IIf(IsNull(!DescricaoCompleta), vbNullString, !DescricaoCompleta)

                                   .MoveNext
                           Loop
                        End If
                   End With

        rstListViewTipoDeEmbalagem.Close
        Set rstListViewTipoDeEmbalagem = Nothing
        S_ListViewColor Me, ListViewTipoDeEmbalagem, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToFirstRegister()
         If F_NavigateRegister(rstTipoDeEmbalagem, MOVE_FIRST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToPreviousRegister()
         If F_NavigateRegister(rstTipoDeEmbalagem, MOVE_PREVIOUS, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToNextRegister()
         If F_NavigateRegister(rstTipoDeEmbalagem, MOVE_NEXT, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToLastRegister()
         If F_NavigateRegister(rstTipoDeEmbalagem, MOVE_LAST, Me) Then SToLoad
        SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
             .PassVarWhoParameters = "Vendas_TabelaTipoDeEmbalagem|ID_TipoDeEmbalagem/DescricaoResumida/DescricaoCompleta|ID_TipoDeEmbalagem/DescricaoResumida/DescricaoCompleta|1|2"
             .PassVarWhoForm = Me.Name
             .PassVarWhoField = "ID"
             .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToExclude
        End If

        If Trim(txtIDTipoDeEmbalagem.Text) = vbNullString Then
           S_ErroBox "Sem Tipo de Embalagem ativa...", "Para poder excluir é necessário que o Tipo de Embalagem esteja ativa em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If

        If MsgBox("Deseja realmente Excluir este Tipo de Embalagem ?", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse

        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Vendas_TabelaTipoDeEmbalagem", txtIDTipoDeEmbalagem.Text, "TipoDeEmbalagem") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewTipoDeEmbalagem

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
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FTipoDeEmbalagem("DescricaoResumida") Then Exit Sub

        S_Message "Gravando..."
                    With rstTipoDeEmbalagem
                           If Trim(txtIDTipoDeEmbalagem.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_TipoDeEmbalagem=" & txtIDTipoDeEmbalagem.Text, , adSearchBackward
                                If Not rstTipoDeEmbalagem.EOF Then
                                   If MsgBox("Tipo de Embalagem já existe, Deseja altera-la ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If

                            !ID_Empresa = EmpresaID
                            !DescricaoResumida = IIf(Trim(txtDescricaoResumida.Text) = vbNullString, Null, txtDescricaoResumida.Text)
                            !DescricaoCompleta = IIf(Trim(txtDescricaoCompleta.Text) = vbNullString, Null, txtDescricaoCompleta.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update

                            SPosicionamento
                   End With

        SListViewTipoDeEmbalagem

        Let lSave = False: S_Buttom "IO", lSave, Me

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
           'On Error GoTo 0
        Else
           'On Error GoTo errGoSToNew
        End If

        S_Message "Limpando campos para novas entradas..."
                        For Each Controles In Me.Controls
                             If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                        Next
                        txtDescricaoResumida.SetFocus

        Let lSave = False: S_Buttom "IO", lSave, Me
        Let pRecordCountActual = rstTipoDeEmbalagem.RecordCount
        S_ShotCutKeyBaseboard rstTipoDeEmbalagem.AbsolutePosition, rstTipoDeEmbalagem.RecordCount, Me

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
              'On Error GoTo 0
           Else
               'On Error GoTo errGoSToLoad
           End If

        SToNew

        With rstTipoDeEmbalagem
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad

               S_Message "Carregando do informação do banco de dados..."
                          txtIDTipoDeEmbalagem.Text = !ID_TipoDeEmbalagem
                          txtCodigo.Text = F_Zero(CStr(!ID_TipoDeEmbalagem), 4)
                          txtDescricaoResumida.Text = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                          txtDescricaoCompleta.Text = IIf(IsNull(!DescricaoCompleta), vbNullString, !DescricaoCompleta)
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

Private Function FTipoDeEmbalagem(Aba As String)
        Dim Flag As Boolean
        Let Flag = True

        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "DescricaoResumida"
                    If Trim(txtDescricaoResumida.Text) = vbNullString Then
                       S_ErroBox "A Tipo de Embalagem não foi preenchida...", _
                                 "Informe o código da Tipo de Embalagem que deseja.", _
                                 "Validação de Campo - Tipo de Embalagem."
                       Flag = False
                    End If
        End Select

        If Not Flag Then
           Select Case Aba
                  Case "DescricaoCompleta": txtDescricaoResumida.SetFocus
           End Select
        End If

        FTipoDeEmbalagem = Flag
        S_EndOFMessage
End Function

Private Sub CommandButtonRodape_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
        mctopbannerTela.BannerDescription = CommandButtonRodape(Index).ToolTipText
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
        Let lSave = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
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
                  Case vbKeyControl
                          Let CountControl = CountControl + 1
                          Select Case CountControl
                                    Case 0: txtDescricaoResumida.SetFocus
                                    Case 1: ListViewTipoDeEmbalagem.SetFocus
                                    Case Else
                                           Let CountControl = 0
                                           txtDescricaoResumida.SetFocus
                          End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           ''On Error GoTo 0
        Else
           ''On Error GoTo errGoForm_Load
        End If

        S_Message "Janela da Tabela de Tipo de Embalagem..."
                  Let VersaoWin = "V1.0.0.2 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela de Tipo de Embalagem", "Embalagem", True, True
                  txtCodigo.BackColor = RGB(192, 223, 239)
                  Show

        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Vendas_TabelaTipoDeEmbalagem") Then GoTo GoF_ResearchTables

        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewTipoDeEmbalagem = "Select * " & _
                                               "From Vendas_TabelaTipoDeEmbalagem " & _
                                               "Where (((Vendas_TabelaTipoDeEmbalagem.FlagExclusao)=False) and ((Vendas_TabelaTipoDeEmbalagem.ID_Empresa)=" & EmpresaID & ")) " & _
                                               "Order By Vendas_TabelaTipoDeEmbalagem.DescricaoResumida"

        S_Message "Abrindo banco de dados..."
                  Set rstTipoDeEmbalagem = CreateObject("ADODB.RecordSet")
                  Set rstTipoDeEmbalagem.ActiveConnection = CnnConexao
                  rstTipoDeEmbalagem.Open SqlViewTipoDeEmbalagem, , adOpenKeyset, adCmdTable

        S_Message "Configuraçao local..."
                  Let lSave = False: S_Buttom "IO", lSave, Me
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstTipoDeEmbalagem.AbsolutePosition, rstTipoDeEmbalagem.RecordCount, Me
                  Let pRecordCountActual = rstTipoDeEmbalagem.RecordCount
                  SListViewTipoDeEmbalagem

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
        'On Error Resume Next

        rstTipoDeEmbalagem.Close
        Set rstTipoDeEmbalagem = Nothing

        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewTipoDeEmbalagem_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewTipoDeEmbalagem, ColumnHeader.Index - 1
End Sub

Private Sub ListViewTipoDeEmbalagem_DblClick()
        SViewTipoDeEmbalagem
End Sub

Private Sub ListViewTipoDeEmbalagem_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewTipoDeEmbalagem
End Sub

Private Sub ToolBarMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
        Select Case Button.Key
               Case "keyExit": SToExit
               Case "keyNew": SToNew
               Case "keySave": SToSave
               Case "keyExclude": SToExclude
               Case "keySearch": SToSearch
               Case "keyReport": SToReport
               Case "keyLast": SToLastRegister
               Case "keyNext": SToNextRegister
               Case "keyPreviuos": SToPreviousRegister
               Case "keyFirst": SToFirstRegister
        End Select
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
        S_Message "Ativando auto busca pelo ID do TipoDeEmbalagem..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstTipoDeEmbalagem
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_TipoDeEmbalagem=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If

        S_EndOFMessage
End Sub

Private Sub txtDescricaoResumida_Change()
        Me.Caption = VersaoWin & "  " & txtDescricaoResumida.Text
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricaoResumida_GotFocus()
        With txtDescricaoResumida
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoResumida_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           With rstTipoDeEmbalagem
                .Find "DescricaoResumida='" & txtDescricaoResumida.Text & "'"
                If Not .EOF Then
                   SToLoad
                   txtDescricaoCompleta.SetFocus
                Else
                   If FTipoDeEmbalagem("DescricaoResumida") Then txtDescricaoCompleta.SetFocus
                End If
           End With
        End If
End Sub

Private Sub txtDescricaoResumida_LostFocus()
        txtDescricaoResumida.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricaoCompleta_Change()
        Let lSave = True: S_Buttom "IO", lSave, Me
End Sub

Private Sub txtDescricaoCompleta_GotFocus()
        With txtDescricaoCompleta
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricaoCompleta_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If IniRegisterFieldLast Then SToSave
        End If
End Sub

Private Sub txtDescricaoCompleta_LostFocus()
        txtDescricaoCompleta.BackColor = IniColorLostFocus
End Sub


