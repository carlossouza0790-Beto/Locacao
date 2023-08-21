VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form ToolsOtimizacaoDatabase 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Otimização do Banco de Dados"
   ClientHeight    =   4560
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6600
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4560
   ScaleWidth      =   6600
   Begin VB.Frame FrameOtimizacao 
      Height          =   4455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6580
      Begin MSComCtl2.Animation AnimationOtimizacao 
         Height          =   735
         Left            =   120
         TabIndex        =   11
         Top             =   3120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   1296
         _Version        =   393216
         FullWidth       =   81
         FullHeight      =   49
      End
      Begin VB.CommandButton CommandOtimizacao 
         Caption         =   "Sair"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   1
         Left            =   3000
         TabIndex        =   9
         Top             =   2160
         Width           =   1695
      End
      Begin VB.CommandButton CommandOtimizacao 
         Caption         =   "Iniciar..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   0
         Left            =   4800
         TabIndex        =   2
         Top             =   2160
         Width           =   1695
      End
      Begin MSComctlLib.ProgressBar ProgressBarTabela 
         Height          =   255
         Left            =   3840
         TabIndex        =   10
         Top             =   3600
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   450
         _Version        =   393216
         BorderStyle     =   1
         Appearance      =   0
      End
      Begin VB.Label LabelRegistro 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "000000"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3840
         TabIndex        =   8
         Top             =   3960
         Width           =   615
      End
      Begin VB.Label LabelTabela 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3840
         TabIndex        =   7
         Top             =   3240
         Width           =   2535
      End
      Begin VB.Label LabelTotalDeTabelas 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "0000"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3720
         TabIndex        =   6
         Top             =   2760
         Width           =   615
      End
      Begin VB.Label LabelOtimizacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de registro na Tabela:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   1200
         TabIndex        =   5
         Top             =   3960
         Width           =   2490
      End
      Begin VB.Label LabelOtimizacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tabela trabalhada:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   1920
         TabIndex        =   4
         Top             =   3240
         Width           =   1725
      End
      Begin VB.Label LabelOtimizacao 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Tabelas no Banco de Dados:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   0
         Left            =   195
         TabIndex        =   3
         Top             =   2760
         Width           =   3450
      End
      Begin VB.Label LabelOtimizacao 
         BackStyle       =   0  'Transparent
         Caption         =   $"Tools_OtimizacaoDatabase.frx":0000
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   1935
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   6375
      End
   End
End
Attribute VB_Name = "ToolsOtimizacaoDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'Private Sub SOtimiza()
'          Dim rstTabela As Recordset
'
'          If MsgBox("TEM CERTEZA QUE DESEJA OTIMIZAR SUA BASE DE DADOS ?" & vbCrLf & _
'                        "Lembramos que não volta ao estado original", _
'                        vbExclamation + vbYesNo + IIf(IniToShowNotStandard, vbDefaultButton2, vbDefaultButton1), _
'                        "Pedido de Otimização") = vbNo Then Exit Sub
'
'          S_Message "Contar as tabelas no banco"
'                        LabelTotalDeTabelas.Caption = dbDatabase.TableDefs.Count
'                        ProgressBarTabela.Min = 1
'                        ProgressBarTabela.Max = dbDatabase.TableDefs.Count
'
'          S_Message "Trabalho na otimizacao"
'                        Dim NewTableLoop As TableDef
'                        Dim NewTablePrp As Property
'                        Dim CountTable As Long
'
'                        'on error GoTo errSOtimiza
'                        'abrindo a primeira tabela
'                        For Each NewTableLoop In dbDatabase.TableDefs
'                            LabelTabela.Caption = NewTableLoop.Name
'                            LabelTabela.Refresh
'
'                            If UCase$(Left$(NewTableLoop.Name, 4)) <> "MSYS" Then
'                                Set rstTabela = dbDatabase.OpenRecordset("Select * From " & NewTableLoop.Name)
'                                With rstTabela
'                                       If .RecordCount > 0 Then
'                                          .MoveLast
'                                          .MoveFirst
'                                       End If
'                                       LabelRegistro.Caption = .RecordCount
'                                       LabelRegistro.Refresh
'
'                                       .Close
'                                       Set rstTabela = Nothing
'                                End With
'                            End If
'
'                            AnimationOtimizacao.Visible = True
'                            AnimationOtimizacao.Open App.Path & "/Findcomp.avi"
'                            AnimationOtimizacao.Play 10
'                            If UCase$(Left$(NewTableLoop.Name, 4)) <> "MSYS" Then
'                               dbDatabase.Execute "Delete * From " & NewTableLoop.Name & " Where FlagExclusao=True"
'                            End If
'                            AnimationOtimizacao.Stop
'                            AnimationOtimizacao.Visible = False
'
'                            Let CountTable = CountTable + 1
'                            ProgressBarTabela.Value = CountTable
'                       Next
'
'                       'on error GoTo 0
'
'                       Set NewTableLoop = Nothing
'                       Set NewTablePrp = Nothing
'
'      S_Message "Encerrando otimizacao"
'                      MsgBox "Otimização concluida com sucesso" & vbCrLf & _
'                                 "Para finalizar o processo, utilize a ferramenta Reparação e Compactação da Base.", _
'                                 vbExclamation, _
'                                 "Otimização Terminada."
'
'       CommandOtimizacao(0).Enabled = False
'       S_EndOFMessage
'       Exit Sub
'
'errSOtimiza:
'              Resume Next
'End Sub
'
'Private Sub CommandOtimizacao_Click(Index As Integer)
'          Select Case Index
'                    Case 0: SOtimiza
'                    Case 1: Unload Me
'          End Select
'End Sub
'
'Private Sub Form_Load()
'        S_Message "Acionando Janela de Otimizacao..."
'        S_CentralizaWin HBSLoc, FerOtimizacaoDatabase, 800
'        If IniToShowWindowsWithEffect Then Call S_ExplodeForm(Me, 500)
'        Show
'
'        S_EndOFMessage
'End Sub
