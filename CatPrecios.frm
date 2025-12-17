VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatPrecios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catálogo de Precios"
   ClientHeight    =   3060
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6195
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   6195
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T1 
      Height          =   285
      Index           =   0
      Left            =   2040
      TabIndex        =   0
      Top             =   1260
      Width           =   1005
      _Version        =   524288
      _ExtentX        =   1773
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T1 
      Height          =   285
      Index           =   1
      Left            =   4980
      TabIndex        =   1
      Top             =   1260
      Width           =   1005
      _Version        =   524288
      _ExtentX        =   1773
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T1 
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   2
      Top             =   1620
      Width           =   1005
      _Version        =   524288
      _ExtentX        =   1773
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T1 
      Height          =   285
      Index           =   3
      Left            =   4980
      TabIndex        =   3
      Top             =   1620
      Width           =   1005
      _Version        =   524288
      _ExtentX        =   1773
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3259
      MouseIcon       =   "CatPrecios.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatPrecios.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2160
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2081
      MouseIcon       =   "CatPrecios.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatPrecios.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2160
      Width           =   855
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   1
      Left            =   2040
      TabIndex        =   7
      Top             =   660
      Width           =   4035
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CatPrecios.frx":1FA8
      Left            =   2040
      List            =   "CatPrecios.frx":1FAA
      TabIndex        =   6
      Top             =   180
      Width           =   4035
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   2220
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6195
      DesignHeight    =   3060
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "CatPrecios.frx":1FAC
      Top             =   2220
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Foraneo Anterior"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   3180
      TabIndex        =   13
      Top             =   1680
      Width           =   1965
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Local Anterior"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   12
      Top             =   1680
      Width           =   1965
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Foraneo Actual"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   3180
      TabIndex        =   11
      Top             =   1320
      Width           =   1965
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Local Actual"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   10
      Top             =   1320
      Width           =   1965
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Familia Composición Tela"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   9
      Top             =   660
      Width           =   1965
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Familia Prenda"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   180
      Width           =   1275
   End
End
Attribute VB_Name = "CatPrecios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatPrecios
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 23/02/2011
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un precio seleccionado de la lista de precios.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            : TFamPrendas, TFamComposiciones, TPrecios
'     Vistas            :
'     Stored Procedures : ComboFamPrendas, ComboFamComposicionTelas, AgregarPrecio, ActualizarPrecio, VerificarExistenciaPrecio,
'                         BuscarPrecio, EliminarPrecio
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion            As New Procesos

Dim mi_conexion           As ADODB.Connection

Dim mi_recordset          As ADODB.Recordset

Dim Query                 As String

Dim mi_comando            As Command

Dim Error                 As Boolean

Dim registro              As Integer

Dim xConta                As Integer

Dim XEmpresaId            As Integer

Dim vFamPrendaId          As Integer

Dim vFamComposicionTelaId As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Familia Prenda
        vFamPrendaId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then 'Familiar Composicion Tela
        vFamComposicionTelaId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub Combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SetSelection 0, Len(T1(Index).Text)
        '.SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub
 
Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T1(Index).Text = Trim(T1(Index).Text)
    
    Select Case Index

        Case 0, 1

            If oDatosCatalogo.Boton = "N" Then
                T1(2).value = IIf(T1(0).value = 0, IIf(Len(Trim(T1(0).value)) <= 0, 0, T1(0).value), T1(0).value)
                T1(3).value = IIf(T1(1).value = 0, IIf(Len(Trim(T1(1).value)) <= 0, 0, T1(1).value), T1(1).value)
            ElseIf oDatosCatalogo.Boton = "C" Then
                T1(0).value = IIf(Len(Trim(T1(0).value)) <= 0, 0, T1(0).value)
                T1(1).value = IIf(Len(Trim(T1(1).value)) <= 0, 0, T1(1).value)
            End If

        Case Else
        
    End Select

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 2
                    T1(Index + 1).SetFocus

                Case 3
                    T1(0).SetFocus
            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oDatosCatalogo.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set CatPrecios = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vFamPrendaId = 0
    vFamComposicionTelaId = 0

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Familia Prenda
        vFamPrendaId = 0
        xQuery = "Execute ComboFamPrendas"
    ElseIf pIndice = 1 Then 'Familiar Composicion Tela
        vFamComposicionTelaId = 0
        xQuery = "Execute ComboFamComposicionTelas"
    End If
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Nuevo()
    Controles1 True
    
    'Familia Prenda
    
    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"
    
    'Familiar Composicion Tela
    
    LlenaCombo1 1
    Combo1(1).Text = "Sin Definir"
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = 0
    Next
    
    T1(0).SetFocus
End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then 'Agrega un precio al catálogo
        xQuery = "Execute AgregarPrecio "
        xQuery = xQuery & "" & vFamPrendaId & ","
        xQuery = xQuery & "" & vFamComposicionTelaId & ","
        xQuery = xQuery & "" & Trim(T1(2).value) & ","
        xQuery = xQuery & "" & Trim(T1(3).value) & ","
        xQuery = xQuery & "" & Trim(T1(0).value) & ","
        xQuery = xQuery & "" & Trim(T1(1).value) & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & oDatosCatalogo.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then 'Modifica un precio
        xQuery = "Execute ActualizarPrecio "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "" & vFamPrendaId & ","
        xQuery = xQuery & "" & vFamComposicionTelaId & ","
        xQuery = xQuery & "" & Trim(T1(2).value) & ","
        xQuery = xQuery & "" & Trim(T1(3).value) & ","
        xQuery = xQuery & "" & Trim(T1(0).value) & ","
        xQuery = xQuery & "" & Trim(T1(1).value) & ","
        xQuery = xQuery & "'" & oDatosCatalogo.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Trim(T1(0).Text) = 0 Or Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Precio Local Actual"
        T1_GotFocus 0
        T1(0).SetFocus
    ElseIf Trim(T1(1).Text) = 0 Or Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Precio Foraneo Actual"
        T1_GotFocus 1
        T1(1).SetFocus
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Precio Local Anterior"
        T1_GotFocus 2
        T1(2).SetFocus
    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Precio Foraneo Anterior"
        T1_GotFocus 3
        T1(3).SetFocus
    
    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Familia Prenda"
        Combo1(0).SetFocus
    ElseIf (Len(Trim(Combo1(1).Text)) <= 0) Or (LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Familia Composicion Tela"
        Combo1(1).SetFocus
    
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, vFamPrendaId, vFamComposicionTelaId) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, vFamPrendaId, vFamComposicionTelaId) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    
        '    ElseIf oDatosCatalogo.Boton = "C" And Not (ExistenciaReg(vFamPrendaId, vFamComposicionTelaId)) Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pPrecioId As Integer, _
                               pFamPrendaId As Integer, _
                               pFamComposicionTelaId As Integer) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaPrecio " & pPrecioId & "," & pFamPrendaId & "," & pFamComposicionTelaId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de Precio"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaCombo1 0 'Familia Prenda
    LlenaCombo1 1 'Familiar Composicion Tela
    
    Error = False
    Call usersesion.Consulta("Execute BuscarPrecio " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            Combo1(0).Text = .Fields("DescripcionPrenda")
            Combo1(1).Text = .Fields("DescripcionComposicion")
            T1(0).Text = .Fields("LocalActual")
            T1(1).Text = .Fields("ForaneoActual")
            T1(2).Text = .Fields("LocalAnterior")
            T1(3).Text = .Fields("ForaneoAnterior")
            vFamPrendaId = .Fields("FamPrendaId")
            vFamComposicionTelaId = .Fields("FamComposicionId")
        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de dar de baja el precio ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarPrecio " & oDatosCatalogo.RegistroId & ",'" & oDatosCatalogo.Usuario & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha dado de baja el precio", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub
