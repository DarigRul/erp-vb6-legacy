VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDatosCatalogo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_RegistroId      As Double

Private m_Empresa         As Integer

Private m_Usuario         As String

Private m_Boton           As String

Private m_Autorizacion    As Boolean

Private m_UsuarioAutorizo As String

Private m_FechaAutorizo   As String

Private Sub Class_Initialize()
    m_RegistroId = 0
    m_Empresa = 0
    m_Usuario = ""
    m_Boton = ""
    m_Autorizacion = False
    m_UsuarioAutorizo = ""
    m_FechaAutorizo = ""
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Property Get RegistroId() As Double

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    RegistroId = m_RegistroId
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Let RegistroId(pvalor As Double)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_RegistroId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Get Empresa() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Empresa = m_Empresa
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Let Empresa(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Empresa = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get Boton() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Boton = m_Boton
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Boton"
    Err.Clear
End Property

Public Property Let Boton(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Boton = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Boton"
    Err.Clear
End Property

Public Property Get Autorizacion() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Autorizacion = m_Autorizacion
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Autorizacion"
    Err.Clear
End Property

Public Property Let Autorizacion(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Autorizacion = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: Autorizacion"
    Err.Clear
End Property

Public Property Get UsuarioAutorizo() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    UsuarioAutorizo = m_UsuarioAutorizo
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: UsuarioAutorizo"
    Err.Clear
End Property

Public Property Let UsuarioAutorizo(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_UsuarioAutorizo = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: UsuarioAutorizo"
    Err.Clear
End Property

Public Property Get FechaAutorizo() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    FechaAutorizo = m_FechaAutorizo
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: FechaAutorizo"
    Err.Clear
End Property

Public Property Let FechaAutorizo(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_FechaAutorizo = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDatosCatalogo, Propiedad: FechaAutorizo"
    Err.Clear
End Property

