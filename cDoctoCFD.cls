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

Private m_RegsCFD           As Boolean

Private m_EsCFD             As String

Private m_TipoDocto         As String

Private m_IdNoDocumento     As Integer

Private m_NoDocumento       As String

Private m_Boton             As String

Private m_Usuario           As String

Private m_Empresa           As Integer

Private m_TipoImpresion     As Integer

Private m_ExisteCFD         As Boolean

Private m_FechaCFD          As Date

Private m_TotalDocto        As Double

Private m_FormaDePago       As String

Private m_CondicionesDePago As String

Private m_FolioAuxiliar     As Double

Private m_MetodoDePago      As String

Private Sub Class_Initialize()
    m_RegsCFD = False
    m_EsCFD = ""
    m_TipoDocto = ""
    m_IdNoDocumento = 0
    m_NoDocumento = "0"
    m_Boton = ""
    m_Usuario = ""
    m_Empresa = 0
    m_TipoImpresion = 0
    m_ExisteCFD = False
    m_FechaCFD = Now()
    m_TotalDocto = 0
    m_FormaDePago = ""
    m_CondicionesDePago = ""
    m_FolioAuxiliar = 0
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

Public Property Let SoloRegsCFD(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_RegsCFD = pvalor
    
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

Public Property Let TipoDocto(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Select Case UCase(pvalor)

        Case "FC", "NC", "PAR"
            m_TipoDocto = pvalor

        Case Else
            m_TipoDocto = ""
            MsgBox "Solo se permiten los siguientes valores: " & Chr(10) & Chr(10) & "(FC=Factura ,NC=Nota de crédito, PAR=Parcialidad)", Box_Informacion, "Clase: cDoctoCFD, Propiedad: TipoDocto"
    End Select
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TipoDocto"
    Err.Clear
End Property

Public Property Get IdNoDocumento() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    IdNoDocumento = m_IdNoDocumento
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: IdNoDocumento"
    Err.Clear
End Property

Public Property Let IdNoDocumento(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_IdNoDocumento = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: IdNoDocumento"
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

Public Property Let Boton(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    '    Select Case UCase(pvalor)
    '        Case "C", "M", "CA", "N", "E", "I"
    m_Boton = pvalor
    '        Case Else
    '            m_Boton = ""
    '            MsgBox "Solo se permiten los siguientes valores: " & Chr(10) & Chr(10) & _
    '                   "C=Consultar, M=Modificar, CA=Cancelar, N=Nuevo, E=Eliminar)", Box_Informacion, "Clase: cDoctoCFD, Propiedad: Boton"
    '    End Select
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Boton"
    Err.Clear
End Property

Public Property Get NoDocumento() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    NoDocumento = m_NoDocumento
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: NoDocumento"
    Err.Clear
End Property

Public Property Let NoDocumento(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_NoDocumento = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: NoDocumento"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get Empresa() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Empresa = m_Empresa
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Let Empresa(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Empresa = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Get EsCFD() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    EsCFD = m_EsCFD
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: EsCFD"
    Err.Clear
End Property

Public Property Let EsCFD(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_EsCFD = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: EsCFD"
    Err.Clear
End Property

Public Property Get TipoImpresion() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    TipoImpresion = m_TipoImpresion
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TipoImpresion"
    Err.Clear
End Property

Public Property Let TipoImpresion(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_TipoImpresion = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TipoImpresion"
    Err.Clear
End Property

Public Property Get ExisteCFD() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    ExisteCFD = m_ExisteCFD
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: ExisteCFD"
    Err.Clear
End Property

Public Property Let ExisteCFD(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_ExisteCFD = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: ExisteCFD"
    Err.Clear
End Property

Public Property Get FechaCFD() As Date

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    FechaCFD = m_FechaCFD
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FechaCFD"
    Err.Clear
End Property

Public Property Let FechaCFD(pvalor As Date)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_FechaCFD = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FechaCFD"
    Err.Clear
End Property

Public Property Get TotalDocto() As Double

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    TotalDocto = m_TotalDocto
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TotalDocto"
    Err.Clear
End Property

Public Property Let TotalDocto(pvalor As Double)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_TotalDocto = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: TotalDocto"
    Err.Clear
End Property

Public Property Get FormaDePago() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    FormaDePago = m_FormaDePago
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FormaDePago"
    Err.Clear
End Property

Public Property Let FormaDePago(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_FormaDePago = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FormaDePago"
    Err.Clear
End Property

Public Property Get CondicionesDePago() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    CondicionesDePago = m_CondicionesDePago
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: CondicionesDePago"
    Err.Clear
End Property

Public Property Let CondicionesDePago(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_CondicionesDePago = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: CondicionesDePago"
    Err.Clear
End Property

Public Property Get FolioAuxiliar() As Double

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    FolioAuxiliar = m_FolioAuxiliar
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FolioAuxiliar"
    Err.Clear
End Property

Public Property Let FolioAuxiliar(pvalor As Double)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    m_FolioAuxiliar = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: FolioAuxiliar"
    Err.Clear
End Property

Public Property Get MetodoDePago() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    MetodoDePago = m_MetodoDePago
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: MetodoDePago"
    Err.Clear
End Property

Public Property Let MetodoDePago(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_MetodoDePago = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cDoctoCFD, Propiedad: MetodoDePago"
    Err.Clear
End Property

