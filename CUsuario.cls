VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_UsuarioId              As Integer

Private m_Usuario                As String

Private m_EsAdministrador        As Boolean

Private m_NombreUsuario          As String

Private m_EditarPedCerradoPorExp As Boolean

Private m_Clave                  As String

Private m_DepartamentoId         As Integer

Private m_EsGerente              As Boolean

Private Sub Class_Initialize()
    m_UsuarioId = 0
    m_Usuario = ""
    m_EsAdministrador = False
    m_NombreUsuario = ""
    m_EditarPedCerradoPorExp = False
    m_Clave = ""
    m_DepartamentoId = 0
    m_EsGerente = False
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Property Get UsuarioId() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    UsuarioId = m_UsuarioId
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: UsuarioId"
    Err.Clear
End Property

Public Property Let UsuarioId(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_UsuarioId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: UsuarioId"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get NombreUsuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    NombreUsuario = m_NombreUsuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: NombreUsuario"
    Err.Clear
End Property

Public Property Let NombreUsuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_NombreUsuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: NombreUsuario"
    Err.Clear
End Property

Public Property Get EsAdministrador() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    EsAdministrador = m_EsAdministrador
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EsAdministrador"
    Err.Clear
End Property

Public Property Let EsAdministrador(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_EsAdministrador = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EsAdministrador"
    Err.Clear
End Property

Public Property Get EditarPedCerradoPorExp() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    EditarPedCerradoPorExp = m_EditarPedCerradoPorExp

    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EditarPedCerradoPorExp"
    Err.Clear
End Property

Public Property Let EditarPedCerradoPorExp(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_EditarPedCerradoPorExp = pvalor

    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EditarPedCerradoPorExp"
    Err.Clear
End Property

Public Property Get Clave() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Clave = m_Clave
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: Clave"
    Err.Clear
End Property

Public Property Let Clave(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Clave = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: Clave"
    Err.Clear
End Property

Public Property Get DepartamentoId() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    DepartamentoId = m_DepartamentoId
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: DepartamentoId"
    Err.Clear
End Property

Public Property Let DepartamentoId(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_DepartamentoId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: DepartamentoId"
    Err.Clear
End Property

Public Property Get EsGerente() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    EsGerente = m_EsGerente
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EsGerente"
    Err.Clear
End Property

Public Property Let EsGerente(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_EsGerente = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cUsuario, Propiedad: EsGerente"
    Err.Clear
End Property

