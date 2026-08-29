VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5760
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   ScaleHeight     =   5760
   ScaleWidth      =   8310
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   735
      Left            =   840
      TabIndex        =   7
      Top             =   360
      Width           =   2775
   End
   Begin VB.TextBox txtEstado 
      Height          =   375
      Left            =   480
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   5280
      Width           =   975
   End
   Begin VB.TextBox txtCidade 
      Height          =   375
      Left            =   480
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   4800
      Width           =   6855
   End
   Begin VB.TextBox txtBairro 
      Height          =   375
      Left            =   480
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   4320
      Width           =   6855
   End
   Begin VB.TextBox txtLogradouro 
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   3840
      Width           =   6855
   End
   Begin VB.TextBox txtRetorno 
      Height          =   375
      Left            =   480
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   3360
      Width           =   6855
   End
   Begin VB.TextBox txtcep 
      Height          =   375
      Left            =   480
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   2760
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   735
      Left            =   1080
      TabIndex        =   0
      Top             =   1560
      Width           =   3015
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private myXML As DOMDocument
Private X As IXMLDOMNode

Private Sub Command1_Click()
    MousePointer = 11
    Dim xlink As String
    Set myXML = New DOMDocument
    myXML.resolveExternals = True
    myXML.validateOnParse = True
    myXML.async = False
    xlink = "http://cep.republicavirtual.com.br/web_cep.php?cep=" & txtcep & "&formato=xml"
       myXML.Load (xlink)
    For Each X In myXML.documentElement.childNodes
        Select Case X.nodeName
               Dim xRua As String
               Dim xtipo As String
               Case Is = "logradouro"
                    xRua = UCase$(X.childNodes(0).Text)
               Case Is = "uf"
                    txtEstado = UCase$(X.childNodes(0).Text)
                    txtEstado = UCase$(X.childNodes(0).Text)
               Case Is = "cidade"
                    txtCidade = UCase$(X.childNodes(0).Text)
               Case Is = "bairro"
                    txtBairro = UCase$(X.childNodes(0).Text)
               Case Is = "tipo_logradouro"
                    xtipo = UCase$(X.childNodes(0).Text)
               Case Is = "resultado_txt"
                    txtRetorno = UCase$(X.childNodes(0).Text)
                    
        End Select
        txtLogradouro = xtipo & " " & xRua
    Next
    MousePointer = 0
End Sub

