VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' En un módulo de clase.
'************************************************************
'* Clase para la utilización de los errores del proyecto
'************************************************************
Option Explicit

Public Event Error(ByVal sTitle As String, _
                   ByVal sErr As String, _
                   ByVal sDescription As String)

Public Sub SetError(ByVal lErrNumber As Long)

    ' Este método desencadena el evento Error
    '
    ' Los números de las cadenas de texto se cargan
    ' desde el archivo de recursos

    Dim sErr As String, sDescription As String

    Select Case lErrNumber

        Case -2147467259
            sDescription = Err.Description
            
        Case Else
            sDescription = Err.Description
    End Select

    ' Desencadeno el evento Error
    RaiseEvent Error("Uniformes Altima", sErr, sDescription)

    ' Elimino las propiedades del objeto Error
    Err.Clear

End Sub
'************************************************************

Public Sub MensajeError()
                        
    MsgBox "Importante:" & vbCrLf & vbCrLf & "               Ocurrio un error al realizar el proceso." & vbCrLf & vbCrLf & "               ¡Por favor ejecuta el proceso otra vez!" & vbCrLf & "               Si el problema persiste cierra la aplicación y" & vbCrLf & "               realiza el proceso con el respaldo generado.", vbCritical, "Uniformes Altima"
    
End Sub

