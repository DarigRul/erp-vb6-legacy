VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cListado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_RegistroId          As Double

Private m_Empresa             As Integer

Private m_Usuario             As String

Private m_Boton               As String

Private m_SinDetalle          As Boolean

Private m_SubTotalInicial     As Variant

Private m_PorcentajeAnticipo  As Variant

Private m_MontoAnticipo       As Variant

Private m_PorcentajeDescuento As Variant

Private m_MontoDescuento      As Variant

Private m_SubTotal            As Variant

Private m_Iva                 As Variant

Private m_Total               As Variant

Private Sub Class_Initialize()
    m_RegistroId = 0
    m_Empresa = 0
    m_Usuario = ""
    m_Boton = ""
    m_SinDetalle = False
    m_SubTotalInicial = 0
    m_PorcentajeAnticipo = 0
    m_MontoAnticipo = 0
    m_PorcentajeDescuento = 0
    m_MontoDescuento = 0
    m_SubTotal = 0
    m_Iva = 0
    m_Total = 0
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
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Let RegistroId(pvalor As Double)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_RegistroId = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: RegistroId"
    Err.Clear
End Property

Public Property Get Empresa() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Empresa = m_Empresa
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Let Empresa(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Empresa = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Empresa"
    Err.Clear
End Property

Public Property Get Usuario() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Usuario = m_Usuario
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Let Usuario(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Usuario = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Usuario"
    Err.Clear
End Property

Public Property Get Boton() As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Boton = m_Boton
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Boton"
    Err.Clear
End Property

Public Property Let Boton(pvalor As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Boton = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Boton"
    Err.Clear
End Property

Public Property Get SinDetalle() As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    SinDetalle = m_SinDetalle
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SinDetalle"
    Err.Clear
End Property

Public Property Let SinDetalle(pvalor As Boolean)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_SinDetalle = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SinDetalle"
    Err.Clear
End Property

Public Property Get SubTotalInicial() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    SubTotalInicial = m_SubTotalInicial
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SubTotalInicial"
    Err.Clear
End Property

Public Property Let SubTotalInicial(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_SubTotalInicial = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SubTotalInicial"
    Err.Clear
End Property

Public Property Get PorcentajeAnticipo() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    PorcentajeAnticipo = m_PorcentajeAnticipo
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: PorcentajeAnticipo"
    Err.Clear
End Property

Public Property Let PorcentajeAnticipo(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_PorcentajeAnticipo = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: PorcentajeAnticipo"
    Err.Clear
End Property

Public Property Get MontoAnticipo() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    MontoAnticipo = m_MontoAnticipo
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: MontoAnticipo"
    Err.Clear
End Property

Public Property Let MontoAnticipo(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_MontoAnticipo = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: MontoAnticipo"
    Err.Clear
End Property

Public Property Get PorcentajeDescuento() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    PorcentajeDescuento = m_PorcentajeDescuento
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: PorcentajeDescuento"
    Err.Clear
End Property

Public Property Let PorcentajeDescuento(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_PorcentajeDescuento = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: PorcentajeDescuento"
    Err.Clear
End Property

Public Property Get MontoDescuento() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    MontoDescuento = m_MontoDescuento
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: MontoDescuento"
    Err.Clear
End Property

Public Property Let MontoDescuento(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_MontoDescuento = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: MontoDescuento"
    Err.Clear
End Property

Public Property Get SubTotal() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    SubTotal = m_SubTotal
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SubTotal"
    Err.Clear
End Property

Public Property Let SubTotal(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_SubTotal = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: SubTotal"
    Err.Clear
End Property

Public Property Get Iva() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Iva = m_Iva
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Iva"
    Err.Clear
End Property

Public Property Let Iva(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Iva = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Iva"
    Err.Clear
End Property

Public Property Get Total() As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Total = m_Total
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Total"
    Err.Clear
End Property

Public Property Let Total(pvalor As Variant)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    m_Total = pvalor
    
    Exit Property

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Clase: cListado, Propiedad: Total"
    Err.Clear
End Property
