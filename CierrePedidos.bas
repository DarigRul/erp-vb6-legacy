Attribute VB_Name = "CierrePedidos"
Option Explicit

Public Function CierreProd(pNoPedido As String, _
                           ByRef pmi_conexion As ADODB.Connection, _
                           ByRef pmi_recordset As ADODB.Recordset, _
                           ByRef pError As Boolean) As Boolean
    'Consulta para saber si el pedido NO esta cerrado por producción
    
    pError = False
    Call usersesion.Consulta("Execute VerificarCierreProd '" & pNoPedido & "'", pmi_conexion, pmi_recordset, pError, False)
    
    If Not pmi_recordset.EOF Then
        CierreProd = True
    Else
        CierreProd = False
    End If

End Function

Public Function CierreExp(pNoPedido As String, _
                          ByRef pmi_conexion As ADODB.Connection, _
                          ByRef pmi_recordset As ADODB.Recordset, _
                          ByRef pError As Boolean) As Boolean
    'Consulta para saber si el pedido NO esta cerrado por expedientes
    
    pError = False
    Call usersesion.Consulta("Execute VerificarCierrePedExp '" & pNoPedido & "'", pmi_conexion, pmi_recordset, pError, False)
    
    If Not pmi_recordset.EOF Then
        CierreExp = True
    Else
        CierreExp = False
    End If

End Function

