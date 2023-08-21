Attribute VB_Name = "BasImagens"
Option Explicit
Public Const nBUFFER As Long = 1024

Rem *** SALVA CAMPO COM IMAGEM ***
Public Sub S_SalveImage(argFields As ADODB.Field, argFile As String)
        Dim b() As Byte
        Dim ff  As Long
        Dim n   As Long
        
        On Error GoTo ErrHandler
        ff = FreeFile
        Open argFile For Binary Access Read As ff
        n = LOF(ff)
        If n Then
           ReDim b(1 To n) As Byte
           Get ff, , b()
        End If
        Close ff
        argFields.Value = b()
        Exit Sub
    
ErrHandler:
    MsgBox "ERROR: " & Err.Description
End Sub
Rem ******************************

Rem *** RECUPERA CAMPO COM IMAGEM ***
Public Function F_RecoverImage(argField As ADODB.Field) As StdPicture
        Dim b()      As Byte
        Dim ff       As Long
        Dim File     As String
        Dim i        As Long
        Dim FileLen  As Long
        Dim Blocks   As Long
        Dim LeftOver As Long
    
        On Error GoTo ErrHandler
        File = "temppic.bmp"
        ff = FreeFile
        Open File For Binary Access Write As ff
        Blocks = Int(argField.ActualSize / nBUFFER)
        LeftOver = argField.ActualSize Mod nBUFFER
        b() = argField.GetChunk(LeftOver)
        Put ff, , b()
        For i = 1 To Blocks
            b() = argField.GetChunk(nBUFFER)
            Put ff, , b()
        Next
        Close ff
        Erase b
        Set F_RecoverImage = LoadPicture(File)
        Kill File
        Exit Function
    
ErrHandler:

End Function
Rem *********************************


