VERSION 5.00
Object = "{6A7266F7-6D3D-11D4-ADFB-0004ACBF1E11}#1.0#0"; "mctopbanner.ocx"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsSensitiveSearchAdvanced 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pesquisa Sensitive Avançanda"
   ClientHeight    =   5085
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7575
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5085
   ScaleWidth      =   7575
   Begin VB.Frame FrameAdvanced 
      Height          =   4095
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   7335
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   2880
         TabIndex        =   20
         Top             =   480
         Width           =   4335
      End
      Begin VB.ComboBox cboCondicaoThree 
         Height          =   315
         Left            =   2880
         TabIndex        =   19
         Top             =   2880
         Width           =   2055
      End
      Begin VB.ComboBox cboCondicaoTwo 
         Height          =   315
         Left            =   2880
         TabIndex        =   18
         Top             =   2040
         Width           =   2055
      End
      Begin VB.ComboBox cboCondicaoOne 
         Height          =   315
         Left            =   2880
         TabIndex        =   17
         Top             =   1200
         Width           =   2055
      End
      Begin VB.TextBox Text2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         MaxLength       =   50
         TabIndex        =   14
         Top             =   2880
         Width           =   2295
      End
      Begin VB.Frame FrameAdvanced 
         BorderStyle     =   0  'None
         Height          =   375
         Index           =   2
         Left            =   2880
         TabIndex        =   11
         Top             =   2400
         Width           =   4335
         Begin VB.OptionButton OptionOperadoresOne 
            Caption         =   "E"
            Height          =   195
            Index           =   3
            Left            =   720
            TabIndex        =   13
            Top             =   120
            Width           =   975
         End
         Begin VB.OptionButton OptionOperadoresOne 
            Caption         =   "Ou"
            Height          =   195
            Index           =   2
            Left            =   2640
            TabIndex        =   12
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         MaxLength       =   50
         TabIndex        =   10
         Top             =   2040
         Width           =   2295
      End
      Begin VB.Frame FrameAdvanced 
         BorderStyle     =   0  'None
         Height          =   375
         Index           =   1
         Left            =   2880
         TabIndex        =   7
         Top             =   1560
         Width           =   4335
         Begin VB.OptionButton OptionOperadoresOne 
            Caption         =   "Ou"
            Height          =   195
            Index           =   1
            Left            =   2640
            TabIndex        =   9
            Top             =   120
            Width           =   975
         End
         Begin VB.OptionButton OptionOperadoresOne 
            Caption         =   "E"
            Height          =   195
            Index           =   0
            Left            =   720
            TabIndex        =   8
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.TextBox txtBusca 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4920
         MaxLength       =   50
         TabIndex        =   6
         Top             =   1200
         Width           =   2295
      End
      Begin VB.ListBox ListCampos 
         Height          =   3375
         Left            =   120
         TabIndex        =   4
         Top             =   480
         Width           =   2655
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonPesquisa 
         Height          =   555
         Index           =   1
         Left            =   4320
         TabIndex        =   15
         ToolTipText     =   "Sistema de pesquisa avançada..."
         Top             =   3480
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   979
         Caption         =   "&Aplicar >>"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonPesquisa 
         Height          =   555
         Index           =   0
         Left            =   5820
         TabIndex        =   16
         ToolTipText     =   "Sair do Sistema de Pesquisa..."
         Top             =   3480
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   979
         Caption         =   "&Sair..."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BackColor       =   14215660
      End
      Begin VB.Label LabelToolsSensitiveSearch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Informe a tabela do banco de dados:"
         Height          =   195
         Index           =   1
         Left            =   2880
         TabIndex        =   21
         Top             =   240
         Width           =   2610
      End
      Begin VB.Label LabelToolsSensitiveSearch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lista de Campos:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label LabelToolsSensitiveSearch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conteúdo?"
         Height          =   195
         Index           =   3
         Left            =   4920
         TabIndex        =   3
         Top             =   960
         Width           =   780
      End
      Begin VB.Label LabelToolsSensitiveSearch 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Condições de Pesquisa?"
         Height          =   195
         Index           =   5
         Left            =   2880
         TabIndex        =   2
         Top             =   960
         Width           =   1755
      End
   End
   Begin prjmctopbanner.mctopbanner mctopbannerTela 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   7575
      _ExtentX        =   13361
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
      Picture         =   "Tools_SensitiveSearchAdvanced.frx":0000
   End
End
Attribute VB_Name = "ToolsSensitiveSearchAdvanced"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Rem ***
' 20/10/06 - Rogério - Diminuir a fonte do caption do banner
Rem ***

Option Explicit
Dim VersaoWin As String
Dim arrayCondicoes(8) As String

Private Sub SToExit()
        Unload Me
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        If IniRegisterSuportShortcutKey Then
           Select Case KeyCode
'                  Case vbKeyF3: SToKeyPress
'                  Case vbKeyF4: SToReport
'                  Case vbKeyF5: If StatusBarShotCut.Panels(1).Enabled Then SToSearch
'                  Case vbKeyF6: If StatusBarShotCut.Panels(2).Enabled Then SToExclude
'                  Case vbKeyF7: If StatusBarShotCut.Panels(3).Enabled Then SToSave
'                  Case vbKeyF8: If StatusBarShotCut.Panels(4).Enabled Then SToNew
'                  Case vbKeyHome: If Shift = 1 Then SToNextRegister
'                  Case vbKeyEnd: If Shift = 1 Then SToPreviousRegister
'                  Case vbKeyPageUp: If Shift = 1 Then SToFirstRegister
'                  Case vbKeyPageDown: If Shift = 1 Then SToLastRegister
                  Case vbKeyEscape: SToExit
           End Select
        End If
End Sub

Private Sub Form_Load()
        On Error GoTo errToolsSensitiveSearch
        
        Let VersaoWin = "Versão 1.0.0.1 - Sistema de Pesquisa Avançanda"
        S_Message "Acionando Procura sensível..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  Me.Caption = VersaoWin
                  S_Windows Me, "Procura Sensível Avançanda.", "Efetue pesquisa avançanda e encontre o que precisar.", False, False
                  Show
          
          S_Message "Carregando combos..."
                    arrayCondicoes(0) = "Nenhum"
                    arrayCondicoes(1) = "(= ) Igual"
                    arrayCondicoes(2) = "(>=) Maior Igual"
                    arrayCondicoes(3) = "(<=) Menor Igual"
                    arrayCondicoes(4) = "(> ) Maior"
                    arrayCondicoes(5) = "(< ) Menor Igual"
                    arrayCondicoes(6) = "(<>) Diferente"
                    arrayCondicoes(7) = "Não Contém"
                    
                    Dim CountForArrayCondicoes As Integer
                    For CountForArrayCondicoes = 0 To 8
                        cboCondicaoOne.AddItem arrayCondicoes(CountForArrayCondicoes)
                        cboCondicaoOne.ItemData(cboCondicaoOne.NewIndex) = CountForArrayCondicoes
                        cboCondicaoTwo.AddItem arrayCondicoes(CountForArrayCondicoes)
                        cboCondicaoTwo.ItemData(cboCondicaoOne.NewIndex) = CountForArrayCondicoes
                        cboCondicaoThree.AddItem arrayCondicoes(CountForArrayCondicoes)
                        cboCondicaoThree.ItemData(cboCondicaoOne.NewIndex) = CountForArrayCondicoes
                    Next
                    cboCondicaoOne.ListIndex = 0
                    cboCondicaoTwo.ListIndex = 0
                    cboCondicaoThree.ListIndex = 0
                    
'          S_Message "Carregando combo de Tipo de Produto..."
'                  Dim rstCondicaoDePesquisa As New ADODB.Recordset
'                  Dim SqlViewCondicaoDePesquisa As String
'
'                  Let SqlViewCondicaoDePesquisa = "SystemTabelaCbo_CondicaoDePesquisa"
'                  Set rstCondicaoDePesquisa = CreateObject("ADODB.RecordSet")
'                  Set rstCondicaoDePesquisa.ActiveConnection = CnnConexao
'                  rstCondicaoDePesquisa.Open SqlViewCondicaoDePesquisa, , adOpenKeyset, adCmdTable
'
'                  With rstCondicaoDePesquisa
'                       If .RecordCount > 0 Then
'                          .MoveLast: .MoveFirst
'                          Do While Not .EOF
'                                   ComboCondicoesDePesquisa.AddItem !Descricao
'                                   ComboCondicoesDePesquisa.ItemData(ComboCondicoesDePesquisa.NewIndex) = !ID_Condicoes
'
'                                   .MoveNext
'                          Loop
'                          ComboCondicoesDePesquisa.ListIndex = ComboCondicoesDePesquisa.ListCount - 1
'                       End If
'                       .Close
'                       Set rstCondicaoDePesquisa = Nothing
'                  End With
'
'          S_Message "Abre a tabela de procura..."
'                    SAnalisando
                            
          S_EndOFMessage
          Exit Sub
        
GoF_ResearchTables:
            S_ErroBox "Tabela não existe...", "A Tabela " & pResearchTables & " não existe no banco de dados atual...", "Verificação de Tabelas..."
            SToExit
            Exit Sub
        
errToolsSensitiveSearch:
          Resume Next
End Sub

Private Sub mcroundbuttonPesquisa_Click(Index As Integer)
        Select Case Index
               Case 0: SToExit
               Case 1
        End Select
End Sub
