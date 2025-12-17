VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCapturaModelo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_TituloVentana As String

Private m_Titulo        As String

Private m_Texto         As String

Private Sub Class_Initialize()
    m_TituloVentana = ""
    m_Titulo = ""
    m_Texto = ""
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Property Get TituloVentana() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    TituloVentana = m_TituloVentana
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: TituloVentana"
    Err.Clear
End Property

Public Property Let TituloVentana(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_TituloVentana = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: TituloVentana"
    Err.Clear
End Property

Public Property Get Titulo() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Titulo = m_Titulo
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: Titulo"
    Err.Clear
End Property

Public Property Let Titulo(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Titulo = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: Titulo"
    Err.Clear
End Property

Public Property Get Texto() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Texto = m_Texto
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: Texto"
    Err.Clear
End Property

Public Property Let Texto(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Texto = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cCapturaModelo, Propiedad: Texto"
    Err.Clear
End Property

