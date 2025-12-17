VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cListados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_RegistroId        As Double

Private m_Empresa           As Integer

Private m_Usuario           As String

Private m_Boton             As String

Private m_UsuarioId         As Integer

Private m_RegistroCancelado As Boolean

Private Sub Class_Initialize()
    m_RegistroId = 0
    m_Empresa = 0
    m_Usuario = ""
    m_Boton = ""
    m_UsuarioId = 0
    m_RegistroCancelado = False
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
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Let RegistroId(pvalor As Double)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_RegistroId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Get Empresa() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Empresa = m_Empresa
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Let Empresa(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Empresa = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get Boton() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Boton = m_Boton
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Boton"
    Err.Clear
End Property

Public Property Let Boton(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Boton = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: Boton"
    Err.Clear
End Property

Public Property Get UsuarioId() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    UsuarioId = m_UsuarioId
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: UsuarioId"
    Err.Clear
End Property

Public Property Let UsuarioId(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_UsuarioId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: UsuarioId"
    Err.Clear
End Property

Public Property Get RegistroCancelado() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    RegistroCancelado = m_RegistroCancelado
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: RegistroCancelado"
    Err.Clear
End Property

Public Property Let RegistroCancelado(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_RegistroCancelado = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListados, Propiedad: RegistroCancelado"
    Err.Clear
End Property

