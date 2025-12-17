VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDatosAutorizacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_GerenteId    As Integer

Private m_Autorizacion As Boolean

Private m_Usuario      As String

Private m_Fecha        As String

Private Sub Class_Initialize()
    m_GerenteId = 0
    m_Autorizacion = False
    m_Usuario = ""
    m_Fecha = ""
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Property Get GerenteId() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    GerenteId = m_GerenteId
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: GerenteId"
    Err.Clear
End Property

Public Property Let GerenteId(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_GerenteId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: GerenteId"
    Err.Clear
End Property

Public Property Get Autorizacion() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Autorizacion = m_Autorizacion
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Autorizacion"
    Err.Clear
End Property

Public Property Let Autorizacion(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Autorizacion = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Autorizacion"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get Fecha() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Fecha = m_Fecha
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Fecha"
    Err.Clear
End Property

Public Property Let Fecha(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Fecha = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosAutorizacion, Propiedad: Fecha"
    Err.Clear
End Property

