VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDoctoCFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_RegsCFD As Boolean
Private m_TipoDocto As String
Private m_NoDocumentoId As Integer
Private m_Boton As String

Private Sub Class_Initialize()
    m_RegsCFD = False
    m_TipoDocto = ""
    m_NoDocumento = 0
    m_Boton = ""
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Property Get SoloRegsCFD() As Boolean
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    SoloRegsCFD = m_RegsCFD
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: SoloRegsCFD"
    Err.Clear
End Property

Public Property Let SoloRegsCFD(pValor As Boolean)
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    m_RegsCFD = pValor
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: SoloRegsCFD"
    Err.Clear
End Property

Public Property Get TipoDocto() As String
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    TipoDocto = m_TipoDocto
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TipoDocto"
    Err.Clear
End Property

Public Property Let TipoDocto(pValor As String)
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    
    Select Case UCase(pValor)
        Case "FC", "NC", "PAR"
            m_TipoDocto = pValor
        Case Else
            m_TipoDocto = ""
            MsgBox "Solo se permiten los siguientes valores: " & Chr(10) & Chr(10) & _
                   "(FC=Factura ,NC=Nota de crédito, PAR=Parcialidad)", Box_Informacion, "Clase: cDoctoCFD, Propiedad: TipoDocto"
    End Select
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TipoDocto"
    Err.Clear
End Property

Public Property Get NoDocumentoId() As Integer
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    NoDocumentoId = m_NoDocumentoId
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: NoDocumentoId"
    Err.Clear
End Property

Public Property Let NoDocumentoId(pValor As Integer)
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    
    m_NoDocumentoId = pValor
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: NoDocumentoId"
    Err.Clear
End Property

Public Property Get Boton() As String
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    Boton = m_Boton
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Boton"
    Err.Clear
End Property

Public Property Let Boton(pValor As String)
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    
    Select Case UCase(pValor)
        Case "C", "M", "CA", "N", "E"
            m_Boton = pValor
        Case Else
            m_Boton = ""
            MsgBox "Solo se permiten los siguientes valores: " & Chr(10) & Chr(10) & _
                   "C=Consultar, M=Modificar, CA=Cancelar, N=Nuevo, E=Eliminar)", Box_Informacion, "Clase: cDoctoCFD, Propiedad: Boton"
    End Select
    
    Exit Property
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Boton"
    Err.Clear
End Property

