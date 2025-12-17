Attribute VB_Name = "mdlRegistroWindows"
Option Explicit

Public Const csRaiz As String = "HKEY_LOCAL_MACHINE\Software\UniformesAltima\SistemaAltima"

Dim vError          As eHKEYError

Dim vTipoValor      As eHKEYDataType

Public Function VerificaRegistro() As Boolean

    Dim viCont         As Integer

    Dim otQR           As cQueryReg

    Dim vnTotRegistros As Integer

    Dim vsLlaves()     As String
  
    VerificaRegistro = False
  
    Set otQR = New cQueryReg
    vnTotRegistros = 0
  
    If otQR.EnumValues(vsLlaves(), csRaiz) Then

        For viCont = 1 To UBound(vsLlaves) Step 2

            Select Case Trim(vsLlaves(viCont))

                Case "Servidor":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "Base":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "Usuario":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "Password":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "Puerto":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "RepAccess":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
        
                Case "Imagenes":

                    If DesencriptaCadena(Trim(vsLlaves(viCont + 1))) = "" Then
                        GoTo FaltanDatos
                    End If

                    vnTotRegistros = vnTotRegistros + 1
            End Select

        Next

    End If
  
    If vnTotRegistros < 7 Then GoTo FaltanDatos
  
    VerificaRegistro = True

    Exit Function
  
FaltanDatos:
    frmRegistro.Show 1
End Function

Public Sub TraeDatosdeRegistro()

    Dim viCont     As Integer

    Dim vsLlaves() As String

    Dim otQR       As cQueryReg
  
    Set otQR = New cQueryReg
  
    If otQR.EnumValues(vsLlaves(), csRaiz) Then

        For viCont = 1 To UBound(vsLlaves) Step 2

            Select Case Trim(vsLlaves(viCont))

                Case "Servidor": vCtlServidor = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "Base": vCtlBase = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "Usuario": vCtlUsuario = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "Password": vCtlPassword = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "Puerto": vCtlPuerto = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "RepAccess": vCtlAccess = DesencriptaCadena(vsLlaves(viCont + 1))

                Case "Imagenes": vCtlImagenes = DesencriptaCadena(vsLlaves(viCont + 1))
            End Select

        Next

    End If

End Sub
