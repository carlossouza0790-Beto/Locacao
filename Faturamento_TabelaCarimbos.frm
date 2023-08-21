VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "fm20.dll"
Object = "{D6DBBF9D-1B9C-4D11-A288-82BBCCEC44BD}#1.0#0"; "SimpleCombo.ocx"
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FaturamentoTabelaCarimbos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "(Tabela) Carimbos - Código Fiscal de Operação"
   ClientHeight    =   7095
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11565
   Icon            =   "Faturamento_TabelaCarimbos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   11565
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5655
      Left            =   10560
      ScaleHeight     =   5655
      ScaleWidth      =   975
      TabIndex        =   13
      Top             =   960
      Width           =   975
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   2
         Left            =   510
         TabIndex        =   14
         ToolTipText     =   "Ir para o Próximo Carimbo."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":548A
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   3
         Left            =   480
         TabIndex        =   15
         ToolTipText     =   "Ir para a último Carimbos."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":60DC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   4
         Left            =   0
         TabIndex        =   16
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":6D2E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   5
         Left            =   0
         TabIndex        =   17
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":C950
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   6
         Left            =   0
         TabIndex        =   18
         ToolTipText     =   "Exclusão do Carimbos."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":D7A2
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   7
         Left            =   0
         TabIndex        =   19
         ToolTipText     =   "Gravar ou Alterar um Carimbo."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":F8DC
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   8
         Left            =   0
         TabIndex        =   20
         ToolTipText     =   "Incluir um novo Cariimbos."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":FD2E
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   0
         Left            =   0
         TabIndex        =   21
         ToolTipText     =   "Ir para a Primeiro Carimbos."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":15FD4
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   495
         Index           =   1
         Left            =   0
         TabIndex        =   22
         ToolTipText     =   "Voltar para o Carimbo anterior."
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":16C26
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   615
         Index           =   9
         Left            =   0
         TabIndex        =   23
         ToolTipText     =   "Sair do cadastro de Carimbos."
         Top             =   5040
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
         Picture         =   "Faturamento_TabelaCarimbos.frx":17878
         BackColor       =   14215660
      End
   End
   Begin VB.Frame FrameCarimbos 
      Height          =   5655
      Index           =   0
      Left            =   40
      TabIndex        =   2
      Top             =   960
      Width           =   10455
      Begin VB.CommandButton CommandButtonTable 
         Appearance      =   0  'Flat
         Height          =   300
         Index           =   0
         Left            =   3960
         Picture         =   "Faturamento_TabelaCarimbos.frx":17CCA
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox txtDescricao 
         BackColor       =   &H00FFFFFF&
         Height          =   660
         Left            =   2520
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         ToolTipText     =   "Informe a descrição mais completa, detalhada do Carimbos. (Tamanho 100 Posições)"
         Top             =   960
         Width           =   7575
      End
      Begin VB.PictureBox PictureBg 
         BackColor       =   &H0000FF00&
         Height          =   375
         Left            =   240
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   7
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
         Left            =   240
         MaxLength       =   20
         TabIndex        =   6
         Top             =   2400
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtCarimbos 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2520
         MaxLength       =   5
         TabIndex        =   0
         ToolTipText     =   "Informe o código do Carimbo."
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtIDCarimbos 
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
         TabIndex        =   4
         Top             =   1320
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSComctlLib.ListView ListViewCarimbos 
         Height          =   3855
         Left            =   2520
         TabIndex        =   3
         ToolTipText     =   "Grade de visualização de Registros..."
         Top             =   1680
         Width           =   7575
         _ExtentX        =   13361
         _ExtentY        =   6800
         View            =   3
         LabelEdit       =   1
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   0
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin SimpleCombo.Combo ComboPosicao 
         Height          =   315
         Left            =   2520
         TabIndex        =   10
         ToolTipText     =   "Informe a posição do carimbo."
         Top             =   600
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         AutoDropDown    =   -1  'True
         BeginProperty ComboFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ListComboWidth  =   0
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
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
         Left            =   1470
         TabIndex        =   9
         ToolTipText     =   "Informe a descrição completo do carimbo."
         Top             =   990
         Width           =   975
      End
      Begin VB.Label labTitulo 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Posição:"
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
         Left            =   1650
         TabIndex        =   8
         Top             =   630
         Width           =   795
      End
      Begin VB.Image Image1 
         Height          =   240
         Left            =   9960
         Picture         =   "Faturamento_TabelaCarimbos.frx":199C4
         Top             =   240
         Width           =   240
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
         Left            =   1620
         TabIndex        =   5
         Top             =   270
         Width           =   825
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   1170
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   11565
      _ExtentX        =   20399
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
      Picture         =   "Faturamento_TabelaCarimbos.frx":1EE4E
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   0
      Left            =   10920
      TabIndex        =   25
      ToolTipText     =   "Ajuda. Informações sobre o cadatro de Cliente."
      Top             =   6720
      Width           =   615
      VariousPropertyBits=   19
      PicturePosition =   327683
      Size            =   "1085;661"
      Picture         =   "Faturamento_TabelaCarimbos.frx":1EE6A
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin MSForms.CommandButton CommandButtonRodape 
      Height          =   375
      Index           =   1
      Left            =   9360
      TabIndex        =   24
      ToolTipText     =   "Números de registro atuais no banco de dados."
      Top             =   6720
      Width           =   1575
      VariousPropertyBits=   19
      Caption         =   "0/0"
      PicturePosition =   327683
      Size            =   "2778;661"
      Picture         =   "Faturamento_TabelaCarimbos.frx":20B74
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   0
      X2              =   11520
      Y1              =   6720
      Y2              =   6720
   End
End
Attribute VB_Name = "FaturamentoTabelaCarimbos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rstCarimbos As New ADODB.Recordset
Dim SqlViewCarimbos As String

Dim lSave As Boolean
Dim lResearchTables As Boolean
Dim pRecordCountActual
Dim LiCarimbosID As ListItem
Dim CountControl As Integer
Dim VersaoWin As String

Private Sub SPosicionamento()
        On Error Resume Next

          With rstCarimbos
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
          S_Reports "rptFaturamentoTabelaCarimbos.rpt", "Faturamento_TabelaCarimbos", cOpcaoDireta, IIf(Trim(txtIDCarimbos.Text) = vbNullString, 0, txtIDCarimbos.Text)
          S_EndOFMessage
End Sub

Private Sub SViewCarimbos()
        Dim Criterio As String
        
        Let Criterio = "ID_Carimbo=" & Trim(Mid((ListViewCarimbos.SelectedItem.Key), 4, Len(ListViewCarimbos.SelectedItem.Key) - 3))
        
        With rstCarimbos
               If .RecordCount > 0 Then .MoveFirst
               .Find Criterio
               If Not .EOF Then SToLoad
        End With
End Sub

Private Sub SToExit()
          Unload Me
End Sub

Private Sub SListViewCarimbos()
        S_Message "Carregando Consulta..."
                  Dim rstListViewCFO As New ADODB.Recordset
                  Dim SqlViewListViewCFO As String
                  
                  Let SqlViewListViewCFO = "SPFaturamento_ListViewCarimbos"
                  Set rstListViewCFO = CreateObject("ADODB.RecordSet")
                  Set rstListViewCFO.ActiveConnection = CnnConexao
                  rstListViewCFO.Open SqlViewListViewCFO, , adOpenForwardOnly, adLockReadOnly
                  
        S_Message "Cria o cabecalho..."
                    With ListViewCarimbos
                           .ColumnHeaders.Clear
                           .ListItems.Clear
                           .ColumnHeaders.Add , , "ID", 0
                           .ColumnHeaders.Add , , "Código", 1000, lvwColumnLeft
                           .ColumnHeaders.Add , , "Posição", 1500, lvwColumnLeft
                           .ColumnHeaders.Add , , "Descrição", 5000, lvwColumnLeft
                     End With
                     
        S_Message "Carga de registro..."
                  With rstListViewCFO
                       If .RecordCount > 0 Then
                          .MoveLast: .MoveFirst
                          Do While Not .EOF
                                   Set LiCarimbosID = ListViewCarimbos.ListItems.Add(, "ID" & Str(!ID_Carimbo), !ID_Carimbo)
                                   LiCarimbosID.SubItems(1) = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                                   LiCarimbosID.SubItems(2) = IIf(IsNull(!Posicao), vbNullString, !Posicao)
                                   LiCarimbosID.SubItems(3) = IIf(IsNull(!Descricao), vbNullString, !Descricao)
                                   
                                   .MoveNext
                           Loop
                        End If
                   End With
        
        rstListViewCFO.Close
        Set rstListViewCFO = Nothing
        S_ListViewColor Me, ListViewCarimbos, PictureBg
        S_EndOFMessage
End Sub

Private Sub SToLastRegister()
        If F_NavigateRegister(rstCarimbos, MOVE_LAST, Me) Then SToLoad
End Sub

Private Sub SToNextRegister()
        If F_NavigateRegister(rstCarimbos, MOVE_NEXT, Me) Then SToLoad
End Sub

Private Sub SToPreviousRegister()
        If F_NavigateRegister(rstCarimbos, MOVE_PREVIOUS, Me) Then SToLoad
End Sub

Private Sub SToFirstRegister()
        If F_NavigateRegister(rstCarimbos, MOVE_FIRST, Me) Then SToLoad
End Sub

Private Sub SToSearch()
        With ToolsSensitiveSearch
               .PassVarWhoParameters = "Faturamento_TabelaCarimbos|ID_Carimbo/Codigo/ID_Posicao|ID_Carimbo/Codigo/ID_Posicao|0|2"
               .Show
        End With

        S_EndOFMessage
End Sub

Private Sub SToExclude()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoSToExclude
        End If

        If Trim(txtIDCarimbos.Text) = vbNullString Then
           S_ErroBox "Sem Carimbo ativo...", "Para poder excluir é necessário ter o Carimbo ativo em tela.", "Exclusão cancelada..."
           GoTo GoSToExcluse
        End If
                    
        If MsgBox("Deseja realmente Excluir este Carimbo << " & txtCarimbos.Text & " >> ", _
                  vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), _
                  "Pedido de Exclusão...") = vbNo Then GoTo GoSToExcluse
                    
        S_Message "Excluindo registro..."
                  If F_ExcludeRegister("Faturamento_TabelaCarimbos", txtIDCarimbos.Text, "Carimbo") Then
                     MsgBox "Exclusão concluida com sucesso...", vbExclamation, "Exclusão de Registro"
                     SToNew
                     rstCarimbos.Requery
                  Else
                     MsgBox "Exclusão NÂO concluida...", vbExclamation, "Exclusão de Registro"
                  End If
                  SListViewCarimbos
                    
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToSave
        End If

        S_Message "Consistindo  dados para gravação..."
                    If Not FCarimbos("Carimbo") Then Exit Sub
                    If Not FCarimbos("Posicao") Then Exit Sub
                    
        S_Message "Gravando..."
                    With rstCarimbos
                           If Trim(txtIDCarimbos.Text) = vbNullString Then
                               .AddNew
                           Else
                                .Find "ID_Carimbo=" & txtIDCarimbos.Text, , adSearchBackward
                                If Not rstCarimbos.EOF Then
                                   If MsgBox("Carimbos já existe, Deseja altera-lo ?", vbInformation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton1, vbDefaultButton2), "Pedido de Alteração...") = vbNo Then GoTo GoSToSave
                                Else
                                    .AddNew
                                End If
                            End If
                    
                            !Codigo = IIf(Trim(txtCarimbos.Text) = vbNullString, Null, txtCarimbos.Text)
                            !ID_Posicao = ComboPosicao.ID
                            !Descricao = IIf(Trim(txtDescricao.Text) = vbNullString, Null, txtDescricao.Text)
                            If IsNull(!DataCadastro) Then !DataCadastro = Date
                            .Update
                            
                            SPosicionamento
                   End With
                   
        SListViewCarimbos
        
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
           'on error GoTo 0
        Else
           'on error GoTo errGoSToNew
        End If
        
        S_Message "Limpando campos para novas entradas..."
                    For Each Controles In Me.Controls
                         If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
                         If TypeOf Controles Is Combo Then Controles.ID = 0
                    Next
                    txtCarimbos.SetFocus
        
        S_LockButton Me, False
        Let pRecordCountActual = rstCarimbos.RecordCount
        S_ShotCutKeyBaseboard rstCarimbos.AbsolutePosition, rstCarimbos.RecordCount, Me
        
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
              'on error GoTo 0
           Else
              'on error GoTo errGoSToLoad
           End If
        
        SToNew
        
        With rstCarimbos
               If .BOF Then GoTo GoSToLoad
               If .EOF Then GoTo GoSToLoad
        
               S_Message "Carregando do informação do banco de dados..."
                          txtIDCarimbos.Text = !ID_Carimbo
                          txtCarimbos.Text = IIf(IsNull(!Codigo), vbNullString, !Codigo)
                          ComboPosicao.ID = !ID_Posicao
                          txtDescricao.Text = IIf(IsNull(!Descricao), vbNullString, !Descricao)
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

Private Function FCarimbos(Aba As String)
        Dim Flag As Boolean
        Let Flag = True
        
        S_Message "Consistencia dos dados..."
        Select Case Aba
               Case "Carimbo"
                    If Trim(txtCarimbos.Text) = vbNullString Then
                       S_ErroBox "O Código do Carimbos não foi preenchido...", _
                                 "Informe o código do Carimbosque deseja.", _
                                 "Validação de Campo - Código do Carimbo."
                       Flag = False
                    End If
               Case "Posicao"
                    If ComboPosicao.ID = 0 Then
                       S_ErroBox "A posição não foi informada.", _
                                 "Informe a posição onde deve impressa o carimbo.", _
                                 "Validação de Campo - Posição do Carimbo."
                       Flag = False
                    End If
        End Select
        
        If Not Flag Then
           Select Case Aba
                  Case "Carimbos": txtCarimbos.SetFocus
                  Case "Posicao": ComboPosicao.SetFocus
           End Select
        End If
        
        FCarimbos = Flag
        S_EndOFMessage
End Function

Private Sub ComboPosicao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
           If FCarimbos("Posicao") Then txtDescricao.SetFocus
        End If
End Sub

Private Sub CommandButtonTable_Click(Index As Integer)
        With ToolsSensitiveSearch
             Select Case Index
                    Case 0
                        .PassVarWhoParameters = "SystemTabelaCbo_PosicaoDoCarimbo|ID_Posicao/Descricao|ID_Posicao/Posição|1|2"
                        .PassVarWhoForm = Me.Name
                        .PassVarWhoField = "ComboPosicao"
             End Select
            .Show
        End With
        
        S_EndOFMessage
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        If IniRegisterLettersUpper Then KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If IniRegisterRemoveAccentedCharacters Then KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniToShowShortcutKeyboardKeys Then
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
                                  Case 0: txtCarimbos.SetFocus
                                  Case 1: ListViewCarimbos.SetFocus
                                  Case Else
                                         Let CountControl = 0
                                         txtCarimbos.SetFocus
                        End Select
           End Select
        End If
End Sub

Private Sub Form_Load()
        If IniToEnvironmentTratamentoDeErros Then
           'on error GoTo 0
        Else
           'on error GoTo errGoForm_Load
        End If
        
        S_Message "Janela da Tabela de Carimbos..."
                  Let VersaoWin = "V1.0.0.1 "
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Tabela Carimbos", "Carimbos.", False, True
                  S_BackColor Me
                  
        S_Message "Verificando se existe arquivo..."
                  If Not F_ResearchTables("Faturamento_TabelaCarimbos") Then GoTo GoF_ResearchTables
        
        S_Message "Estabelecendo Senteça de conexão..."
                  Let SqlViewCarimbos = "Select * " & _
                                        "From Faturamento_TabelaCarimbos " & _
                                        "Where ((Faturamento_TabelaCarimbos.FlagExclusao)=False) " & _
                                        "Order By Faturamento_TabelaCarimbos.Codigo"
                                            
        S_Message "Abrindo banco de dados..."
                  Set rstCarimbos = CreateObject("ADODB.RecordSet")
                  Set rstCarimbos.ActiveConnection = CnnConexao
                  rstCarimbos.Open SqlViewCarimbos, , adOpenKeyset, adCmdTable
                  
        S_Message "Carregando combo..."
                  Dim rstComboPosicao As New ADODB.Recordset
                  Dim cmdComboPosicao As New ADODB.Command
                  
                  Set cmdComboPosicao.ActiveConnection = CnnConexao
                      cmdComboPosicao.CommandText = "SPFaturamento_CboPosicaoCarimbo"
                  Set rstComboPosicao = cmdComboPosicao.Execute(, Array(EmpresaID), adCmdStoredProc)
                  With rstComboPosicao
                       If .RecordCount > 0 Then .MoveFirst
                       ComboPosicao.DataArray = .GetRows(.RecordCount)
                       .Close
                       Set rstComboPosicao = Nothing
                       Set cmdComboPosicao = Nothing
                  End With
                  
        S_Message "Configuraçao local..."
                  S_LockButton Me, False
                  Let CountControl = 1
                  S_ShotCutKeyBaseboard rstCarimbos.AbsolutePosition, rstCarimbos.RecordCount, Me
                  Let pRecordCountActual = rstCarimbos.RecordCount
                  SListViewCarimbos
        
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
        
        rstCarimbos.Close
        Set rstCarimbos = Nothing
        
        If IniActionStartWindows Then
           S_WriteINI App.Path & "\Inicializador.ini", "Windows", "LastWindows", Me.Name
        End If
End Sub

Private Sub ListViewCarimbos_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
        S_SortKeyListView ListViewCarimbos, ColumnHeader.Index - 1
End Sub

Private Sub ListViewCarimbos_DblClick()
        SViewCarimbos
End Sub

Private Sub ListViewCarimbos_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then SViewCarimbos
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
        S_Message "Ativando auto busca pelo ID do Carimbos..."
                  If Trim(txtAutomatico.Text) <> vbNullString Then
                     With rstCarimbos
                          If .RecordCount > 0 Then .MoveFirst
                             .Find "ID_Carimbos=" & txtAutomatico.Text
                             If Not .EOF Then SToLoad
                     End With
                  End If
                    
        S_EndOFMessage
End Sub

Private Sub txtCarimbos_Change()
        Me.Caption = VersaoWin & " " & txtCarimbos.Text
        S_LockButton Me, True
End Sub

Private Sub txtCarimbos_GotFocus()
        With txtCarimbos
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtCarimbos_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If FCarimbos("Carimbos") Then
               With rstCarimbos
                    If .RecordCount > 0 Then .MoveFirst
                    .Find "Codigo='" & txtCarimbos.Text & "'"
                    If Not .EOF Then SToLoad
               End With
            End If
            ComboPosicao.SetFocus
        ElseIf KeyAscii <> 8 And KeyAscii < 47 Or KeyAscii > 57 Then
               KeyAscii = 0
        End If
End Sub

Private Sub txtCarimbos_LostFocus()
        txtCarimbos.BackColor = IniColorLostFocus
End Sub

Private Sub txtDescricao_GotFocus()
        With txtDescricao
             .SelLength = .MaxLength
             .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtDescricao_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then SToSave
End Sub

Private Sub txtDescricao_LostFocus()
        txtDescricao.BackColor = IniColorLostFocus
End Sub
