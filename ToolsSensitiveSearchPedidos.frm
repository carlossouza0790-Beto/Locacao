VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0490D32A-C5E3-466E-8AF4-E9F946A45ECC}#1.0#0"; "mcbuttonsv102.ocx"
Begin VB.Form ToolsSensitiveSearchPedidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Pedidos"
   ClientHeight    =   8160
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   15525
   Icon            =   "ToolsSensitiveSearchPedidos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8160
   ScaleWidth      =   15525
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameConsulta 
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15495
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid MSHFlexGridConsultas 
         Height          =   4815
         Left            =   120
         TabIndex        =   4
         Top             =   2280
         Width           =   15255
         _ExtentX        =   26908
         _ExtentY        =   8493
         _Version        =   393216
         ForeColorFixed  =   8388608
         Appearance      =   0
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Frame Frame8 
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
         Height          =   1935
         Left            =   2760
         TabIndex        =   1
         Top             =   240
         Width           =   12615
         Begin VB.TextBox TxtEquipamento 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3360
            MaxLength       =   100
            TabIndex        =   14
            ToolTipText     =   "Informe o que deseja pesquisar"
            Top             =   1320
            Width           =   7095
         End
         Begin VB.TextBox txtPesquisa 
            Appearance      =   0  'Flat
            Height          =   300
            Left            =   3360
            MaxLength       =   100
            TabIndex        =   11
            ToolTipText     =   "Informe o que deseja pesquisar"
            Top             =   600
            Width           =   7095
         End
         Begin VB.Frame Frame1 
            Caption         =   "Pesquisar por:"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1575
            Left            =   360
            TabIndex        =   6
            Top             =   240
            Width           =   2895
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Equipamento"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Index           =   4
               Left            =   600
               TabIndex        =   13
               Top             =   1200
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Fatura"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Index           =   2
               Left            =   600
               TabIndex        =   10
               Top             =   720
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Cliente"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Index           =   1
               Left            =   600
               TabIndex        =   9
               Top             =   480
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Contrato"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Index           =   0
               Left            =   600
               TabIndex        =   8
               Top             =   240
               Value           =   -1  'True
               Width           =   2175
            End
            Begin VB.OptionButton OptPesquisa 
               Caption         =   "Obra"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   255
               Index           =   3
               Left            =   600
               TabIndex        =   7
               Top             =   960
               Width           =   2175
            End
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   1
            Left            =   10680
            TabIndex        =   2
            ToolTipText     =   "Pesquisar Lançamentos"
            Top             =   240
            Width           =   1815
            _ExtentX        =   3201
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
            Picture         =   "ToolsSensitiveSearchPedidos.frx":1CFA
            BackColor       =   14215660
         End
         Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
            Height          =   615
            Index           =   2
            Left            =   10680
            TabIndex        =   3
            ToolTipText     =   "Retirar Filtro"
            Top             =   960
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   1085
            Caption         =   "Retirar Filtro"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Picture         =   "ToolsSensitiveSearchPedidos.frx":1F03
            BackColor       =   14215660
         End
         Begin VB.Label lblEquipamento 
            Caption         =   "Equipamento"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   3360
            TabIndex        =   15
            Top             =   1080
            Width           =   1695
         End
         Begin VB.Label Label3 
            Caption         =   "Descrição"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   3360
            TabIndex        =   12
            Top             =   360
            Width           =   1695
         End
      End
      Begin mccommandv102.mcroundbutton mcroundbuttonMenu 
         Height          =   735
         Index           =   0
         Left            =   12840
         TabIndex        =   5
         ToolTipText     =   "Sair de Eventos"
         Top             =   7200
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   1296
         Caption         =   "Sair"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "ToolsSensitiveSearchPedidos.frx":20EC
         BackColor       =   14215660
      End
      Begin VB.Image Image2 
         Height          =   1815
         Left            =   120
         Picture         =   "ToolsSensitiveSearchPedidos.frx":22E3
         Top             =   120
         Width           =   1815
      End
   End
End
Attribute VB_Name = "ToolsSensitiveSearchPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CountAll As Integer
Dim WhereIm As Boolean
Dim CountControl As Integer
Dim Wy As Integer
Dim Forloop As Integer
Dim DoisParametros As Boolean
Private myWhoParameters As Variant
Private myWhoForm As Variant
Private myWhoField As Variant
Private myWhoRelationShip As Variant
Private myWhoSql As Variant

Public Property Let PassVarWhoParameters(ByVal vNewValue As Variant)
         myWhoParameters = vNewValue
End Property

Public Property Let PassVarWhoForm(ByVal vNewValue As Variant)
         myWhoForm = vNewValue
End Property

Public Property Let PassVarWhoField(ByVal vNewValue As Variant)
         myWhoField = vNewValue
End Property

Public Property Let PassVarWhoRelationShip(ByVal vNewValue As Variant)
         myWhoRelationShip = vNewValue
End Property

Public Property Let PassVarWhoSql(ByVal vNewValue As Variant)
         myWhoSql = vNewValue
End Property

Private Sub SortByColumn(ByVal sort_column As Integer)
   
    MSHFlexGridConsultas.Visible = False
    MSHFlexGridConsultas.Refresh

    ' Classifica usando a coluna clicada.
    MSHFlexGridConsultas.Col = sort_column
    MSHFlexGridConsultas.ColSel = sort_column
    MSHFlexGridConsultas.Row = 0
    MSHFlexGridConsultas.RowSel = 0

    ' Se esta for uma nova coluna de classificação, classifique em ordem crescente.
    ' Caso contrário, altere a ordem de classificação que usamos.
    If m_SortColumn <> sort_column Then
        m_SortOrder = flexSortGenericAscending
    ElseIf m_SortOrder = flexSortGenericAscending Then
        m_SortOrder = flexSortGenericDescending
    Else
     m_SortOrder = flexSortGenericAscending
    End If
    MSHFlexGridConsultas.Sort = m_SortOrder

    ' Restaura o nome da coluna de classificação anterior.
    If m_SortColumn >= 0 Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = _
            Mid$(MSHFlexGridConsultas.TextMatrix(0, m_SortColumn), 3)
    End If

    ' Exibe o nome da nova coluna de classificação.
    m_SortColumn = sort_column
    If m_SortOrder = flexSortGenericAscending Then
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "> " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    Else
        MSHFlexGridConsultas.TextMatrix(0, m_SortColumn) = "< " & _
            MSHFlexGridConsultas.TextMatrix(0, m_SortColumn)
    End If
    ' Exibe o FlexGrid.
    MSHFlexGridConsultas.Visible = True
End Sub

Private Sub FiltrarLctos()
             On Error GoTo errorFiltrarLactos
    
             Dim Consulta As String
             Dim Parametro As String
             Dim Parametro2 As String
             Dim rstPesquisarEventos As New ADODB.Recordset
             Dim cmdPesquisarEventos As New ADODB.Command
            
             DoisParametros = False
            
             If Len(txtPesquisa.Text) > 2 Then
                                               
                      'pesquisa por contrato
                      If OptPesquisa(0).Value Then
                            Select Case myWhoForm
                                         Case "VendasOrcamentos"
                                             Consulta = "SP_ReturnConsultaOrcamentosPorContrato"
                                         Case "VendasOrcamentosFuros"
                                             Consulta = "SP_ReturnConsultaOrcamentoFurosPorContrato"
                                         Case "Orcamento_Manutencao"
                                             Consulta = "SP_ReturnConsultaOrcamentoManutencaoPorContrato"
                                         
                                 End Select
                                 Parametro = txtPesquisa.Text
                       End If
                        
                      'pesquisa por cliente
                       If OptPesquisa(1).Value Then
                           Select Case myWhoForm
                                   Case "VendasOrcamentos"
                                        Consulta = "SP_ReturnConsultaOrcamentosPorCliente"
                                   Case "VendasOrcamentosFuros"
                                        Consulta = "SP_ReturnConsultaOrcamentoFurosPorCliente"
                                   Case "Orcamento_Manutencao"
                                        Consulta = "SP_ReturnConsultaOrcamentoManutencaoPorCliente"
                                   Case "Orcamento_Equipamentos"
                                        Consulta = "SP_ReturnConsultaOrcamentoEquipamentoPorCliente"
                                 
                             End Select
                             Parametro = "%" & txtPesquisa.Text & "%"
                        End If
                        'pesquisa por Fatura
                        If OptPesquisa(2).Value Then
                               Select Case myWhoForm
                                   Case "VendasOrcamentos"
                                        Consulta = "SP_ReturnConsultaOrcamentosPorFatura"
                                   Case "VendasOrcamentosFuros"
                                        Consulta = "SP_ReturnConsultaOrcamentoFurosPorFatura"
                                   Case "Orcamento_Manutencao"
                                        Consulta = "SP_ReturnConsultaOrcamentoManutencaoPorFatura"
                              End Select
                              Parametro = txtPesquisa.Text
                        End If
                        
                         'pesquisa por Obra
                        If OptPesquisa(3).Value Then
                               Select Case myWhoForm
                                   Case "VendasOrcamentos"
                                        Consulta = "SP_ReturnConsultaOrcamentosPorObra"
                                   Case "VendasOrcamentosFuros"
                                        Consulta = "SP_ReturnConsultaOrcamentoFurosPorObra"
                                   Case "Orcamento_Manutencao"
                                        Consulta = "SP_ReturnConsultaOrcamentoManutencaoPorObra"
                              End Select
                              Parametro = "%" & txtPesquisa.Text & "%"
                        End If
                        If OptPesquisa(4).Value Then
                               
                               Select Case myWhoForm
                                   Case "VendasOrcamentos"
                                        If txtEquipamento.Text = "" Then
                                             Consulta = "SP_ReturnConsultaOrcamentosPorCliente"
                                             Parametro = "%" & txtPesquisa.Text & "%"
                                        Else
                                             Consulta = "SP_ReturnConsultaOrcamentosPorEquipamento"
                                             Parametro = "%" & txtPesquisa.Text & "%"
                                             Parametro2 = "%" & txtEquipamento.Text & "%"
                                             DoisParametros = True
                                        End If
                               End Select
                               
                        End If
                        If Parametro = "" Then
                           MsgBox "Nenhum parametro definido. Escolha um campo para efetuar a pesquisa", vbExclamation, "Consistencia de Pesquisa"
                           Exit Sub
                        End If
                        
                        Set cmdPesquisarEventos.ActiveConnection = CnnConexao
                            cmdPesquisarEventos.CommandText = Consulta
                        If DoisParametros Then
                             Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Array(Parametro, Parametro2), adCmdStoredProc)
                        Else
                              Set rstPesquisarEventos = cmdPesquisarEventos.Execute(, Parametro, adCmdStoredProc)
                        End If
                        If myWhoForm = "Orcamento_Equipamentos" Then
                              With rstPesquisarEventos
                                     STitleOrcamentoEquipamentos
                                     If .RecordCount > 0 Then
                                        Do While Not .EOF
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = !ID_Orcamento
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!TotalOrcamento), vbNullString, Format(!TotalOrcamento, cMaskCurrency))
                                                 S_FlexGridColor MSHFlexGridConsultas
                                                 MSHFlexGridConsultas.AddItem vbNullString
                                                 .MoveNext
                                        Loop
                                     End If
                                End With
                        Else
                                With rstPesquisarEventos
                                     STitle
                                     If .RecordCount > 0 Then
                                        Do While Not .EOF
                                           If myWhoForm = "Orcamento_Manutencao" Then
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Equipamento), vbNullString, !Equipamento)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Fatura), vbNullString, !Fatura)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!subcontrato), vbNullString, !subcontrato)
                                                 MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 8) = "MANUTENÇÃO" 'IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                           
                                           Else
                                                 If DoisParametros Then
                                                         MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!DescricaoResumida), vbNullString, !DescricaoResumida)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                 Else
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 0) = !ID_Orcamento
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 1) = F_Zero(!ID_Orcamento, 5)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 2) = IIf(IsNull(!DataCadastro), vbNullString, !DataCadastro)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 3) = IIf(IsNull(!Cliente), vbNullString, !Cliente)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 4) = IIf(IsNull(!Obra), vbNullString, !Obra)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 5) = IIf(IsNull(!Fatura), vbNullString, !Fatura)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 6) = IIf(IsNull(!Contrato), vbNullString, !Contrato)
                                                        MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Rows - 1, 7) = IIf(IsNull(!Situacao), vbNullString, !Situacao)
                                                 End If
                                           End If
                                           'S_FlexGridColor MSHFlexGridConsultas
                                           MSHFlexGridConsultas.AddItem vbNullString
                                           .MoveNext
                                        Loop
                                     End If
                                End With
                        End If
              End If
errorFiltrarLactos:
            S_EndOFMessage
End Sub
Private Sub DesfazerFiltro()
          Dim Controles As Control
          For Each Controles In Me.Controls
              If TypeOf Controles Is TextBox Then Controles.Text = vbNullString
          Next
          STitle
          txtPesquisa.SetFocus
          Exit Sub
        
trata_erro:
        MsgBox Err.Description
ErrorImport:
       S_EndOFMessage
End Sub

Private Sub STitle()
        S_Message "Montando Grid de Eventos..."
        If myWhoForm = "Orcamento_Manutencao" Or myWhoForm = "Orcamento_Equipamentos" Then
                With MSHFlexGridConsultas
                     .Clear: .Rows = 2: .Cols = 9: .Row = 0
                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                     .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignCenterCenter
                     .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignCenterCenter
                     .Col = 3: .Text = "Cliente": .ColWidth(3) = 5150: .ColAlignment(3) = flexAlignLeftCenter
                     .Col = 4: .Text = "Equipamento": .ColWidth(4) = 3700: .ColAlignment(4) = flexAlignLeftCenter
                     .Col = 5: .Text = "Fatura": .ColWidth(5) = 900: .ColAlignment(5) = flexAlignCenterCenter
                     .Col = 6: .Text = "Contrato": .ColWidth(6) = 1000: .ColAlignment(6) = flexAlignCenterCenter
                     .Col = 7: .Text = "SubContr.": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignCenterCenter
                     .Col = 8: .Text = "Status": .ColWidth(8) = 1450: .ColAlignment(8) = flexAlignCenterCenter
                     
                End With
                OptPesquisa(3).Visible = False
      
        Else
                If DoisParametros Then
                       With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 8: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Pedido": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignCenterCenter
                             .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignCenterCenter
                             .Col = 3: .Text = "Cliente": .ColWidth(3) = 3500: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Obra": .ColWidth(4) = 3500: .ColAlignment(4) = flexAlignLeftCenter
                             .Col = 5: .Text = "Equipamento": .ColWidth(5) = 3700: .ColAlignment(5) = flexAlignLeftCenter
                             .Col = 6: .Text = "Contrato": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignCenterCenter
                             .Col = 7: .Text = "Status": .ColWidth(7) = 1610: .ColAlignment(7) = flexAlignCenterCenter
                             
                        End With
                Else
                        With MSHFlexGridConsultas
                             .Clear: .Rows = 2: .Cols = 8: .Row = 0
                             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                             .Col = 1: .Text = "Pedido": .ColWidth(1) = 900: .ColAlignment(1) = flexAlignCenterCenter
                             .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignCenterCenter
                             .Col = 3: .Text = "Cliente": .ColWidth(3) = 5380: .ColAlignment(3) = flexAlignLeftCenter
                             .Col = 4: .Text = "Obra": .ColWidth(4) = 4000: .ColAlignment(4) = flexAlignLeftCenter
                             .Col = 5: .Text = "Fatura": .ColWidth(5) = 1000: .ColAlignment(5) = flexAlignCenterCenter
                             .Col = 6: .Text = "Contrato": .ColWidth(6) = 1100: .ColAlignment(6) = flexAlignCenterCenter
                             .Col = 7: .Text = "Status": .ColWidth(7) = 1610: .ColAlignment(7) = flexAlignCenterCenter
                             
                        End With
                 End If
                OptPesquisa(3).Visible = True
        End If
        
        
        S_EndOFMessage
End Sub
Private Sub STitleOrcamentosPorEquipamento()
            With MSHFlexGridConsultas
                     .Clear: .Rows = 2: .Cols = 9: .Row = 0
                     .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
                     .Col = 1: .Text = "Pedido": .ColWidth(1) = 800: .ColAlignment(1) = flexAlignCenterCenter
                     .Col = 2: .Text = "Data": .ColWidth(2) = 1200: .ColAlignment(2) = flexAlignCenterCenter
                     .Col = 3: .Text = "Cliente": .ColWidth(3) = 5150: .ColAlignment(3) = flexAlignLeftCenter
                     .Col = 4: .Text = "Equipamento": .ColWidth(4) = 3700: .ColAlignment(4) = flexAlignLeftCenter
                     .Col = 5: .Text = "Fatura": .ColWidth(5) = 900: .ColAlignment(5) = flexAlignCenterCenter
                     .Col = 6: .Text = "Contrato": .ColWidth(6) = 1000: .ColAlignment(6) = flexAlignCenterCenter
                     .Col = 7: .Text = "SubContr.": .ColWidth(7) = 1000: .ColAlignment(7) = flexAlignCenterCenter
                     .Col = 8: .Text = "Status": .ColWidth(8) = 1450: .ColAlignment(8) = flexAlignCenterCenter
                     
                End With
End Sub
Private Sub STitleOrcamentoEquipamentos()
       With MSHFlexGridConsultas
             .Clear: .Rows = 2: .Cols = 6: .Row = 0
             .Col = 0: .Text = "": .ColWidth(0) = 0: .ColAlignment(0) = flexAlignCenterCenter
             .Col = 1: .Text = "Pedido": .ColWidth(1) = 1000: .ColAlignment(1) = flexAlignCenterCenter
             .Col = 2: .Text = "Data": .ColWidth(2) = 1500: .ColAlignment(2) = flexAlignCenterCenter
             .Col = 3: .Text = "Cliente": .ColWidth(3) = 5950: .ColAlignment(3) = flexAlignLeftCenter
             .Col = 4: .Text = "Obra": .ColWidth(4) = 5100: .ColAlignment(4) = flexAlignLeftCenter
             .Col = 5: .Text = "Valor": .ColWidth(5) = 1500: .ColAlignment(5) = flexAlignRightCenter
        End With
        S_EndOFMessage
End Sub

Private Sub SToExit()
        Unload Me
End Sub

Private Function FInicializador(aField As String) As Boolean
        Dim Flag As Boolean
        
        Let Flag = True
End Function

Private Sub ComboClienteConsulta_KeyPress(KeyAscii As Integer)
         If KeyAscii = vbKeyReturn Then mcroundbuttonMenu(1).SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        KeyAscii = F_ChangerAccent(Asc(Chr(KeyAscii)))
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
        Select Case KeyCode
               Case vbKeyEscape: SToExit
        End Select
End Sub

Private Sub Form_Load()
        On Error GoTo errGoForm_Load
        
        S_Message "Acionando Tela de Eventos..."
                  S_CenterFormsSon HBSLoc, Me, 800
                  S_BackColor Me
                  Me.Top = 60
                  Show
'                  If myWhoForm = "Orcamento_Equipamentos" Then
'                      Label1.Visible = False
'                      Label2.Visible = False
'                      txtFaturaConsulta.Visible = False
'                      txtContratoConsulta.Visible = False
'                  End If
                  txtEquipamento.Visible = False
                  txtEquipamento.Text = vbNullString
                  lblEquipamento.Visible = False
                  STitle
                  WhereIm = False
                  txtPesquisa.SetFocus
                  
        S_EndOFMessage
        Exit Sub

            
errGoForm_Load:
        S_EndOFMessage
        
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
        On Error Resume Next
End Sub


Private Sub mcroundbuttonMenu_Click(Index As Integer)
        
        For CountForButton = 0 To mcroundbuttonMenu.Count - 1
            'mcroundbuttonMenu(CountForButton).BackColor = RGB(192, 223, 239)
        Next
        mcroundbuttonMenu(Index).BackColor = RGB(255, 223, 85)
        
        Select Case Index
               Case 0: SToExit
               Case 1:  FiltrarLctos
               Case 2: DesfazerFiltro
        End Select
End Sub


Private Sub MSHFlexGridConsultas_DblClick()
        If MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0) <> vbNullString Then
        
              Select Case myWhoForm
                   Case "VendasOrcamentos"
                          VendasOrcamentos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "VendasOrcamentosFuros"
                          VendasOrcamentosFuros.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                   Case "Orcamento_Manutencao"
                          
                          Orcamento_Manutencao.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                  Case "Orcamento_Equipamentos"
                          Orcamento_Equipamentos.txtAutomatico.Text = MSHFlexGridConsultas.TextMatrix(MSHFlexGridConsultas.Row, 0)
                          
              End Select
              SToExit
        End If
End Sub

Private Sub MSHFlexGridConsultas_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
        If MSHFlexGridConsultas.MouseRow <> 0 Then Exit Sub
        SortByColumn MSHFlexGridConsultas.MouseCol
End Sub

Private Sub OptPesquisa_Click(Index As Integer)
        txtPesquisa.SetFocus
        If OptPesquisa(4).Value Then
           txtEquipamento.Visible = True
           txtEquipamento.Text = vbNullString
           lblEquipamento.Visible = True
        Else
           txtEquipamento.Visible = False
           lblEquipamento.Visible = False
        End If
End Sub

Private Sub txtEquipamento_Change()
        FiltrarLctos
End Sub

Private Sub txtPesquisa_Change()
        FiltrarLctos
End Sub

Private Sub txtPesquisa_GotFocus()
        With txtPesquisa
                .SelLength = Len(.Text)
                .BackColor = IniColorGoFocus
        End With
End Sub

Private Sub txtPesquisa_KeyPress(KeyAscii As Integer)
        If KeyAscii = vbKeyReturn Then
            If OptPesquisa(0).Value Then txtPesquisa.Text = F_Zero(txtPesquisa.Text, 5)
            mcroundbuttonMenu(1).SetFocus
        End If
End Sub

Private Sub txtPesquisa_LostFocus()
        txtPesquisa.BackColor = IniColorLostFocus
End Sub

