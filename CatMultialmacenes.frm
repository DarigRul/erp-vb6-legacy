VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CatMultialmacenes 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3510
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5460
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3510
   ScaleWidth      =   5460
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   2
      Left            =   1110
      MaxLength       =   10
      TabIndex        =   9
      Top             =   1590
      Width           =   3945
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1080
      MaxLength       =   10
      TabIndex        =   7
      Top             =   1170
      Width           =   3975
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2340
      MouseIcon       =   "CatMultialmacenes.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatMultialmacenes.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2520
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3525
      MouseIcon       =   "CatMultialmacenes.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatMultialmacenes.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2520
      Width           =   855
   End
   Begin VB.ComboBox cmbAlmacen 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CatMultialmacenes.frx":1FA8
      Left            =   1110
      List            =   "CatMultialmacenes.frx":1FAA
      TabIndex        =   1
      Top             =   300
      Width           =   3975
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1080
      MaxLength       =   10
      TabIndex        =   0
      Top             =   750
      Width           =   3975
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   660
      Top             =   2580
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5460
      DesignHeight    =   3510
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1260
      OleObjectBlob   =   "CatMultialmacenes.frx":1FAC
      Top             =   2580
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Columna:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   8
      Top             =   1620
      Width           =   675
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fila:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   270
      TabIndex        =   6
      Top             =   1230
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Almacen:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   270
      TabIndex        =   5
      Top             =   330
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Anaquel:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   810
      Width           =   645
   End
End
Attribute VB_Name = "CatMultialmacenes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Dim xConta       As Integer

Dim XEmpresaId   As Integer

Dim vAlmacenId   As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub cmbAlmacen_Click(Index As Integer)

    If Index = 0 Then 'Familia Genero
        vAlmacenId = cmbAlmacen(Index).ItemData(cmbAlmacen(Index).ListIndex)
    End If

End Sub

Private Sub cmbAlmacen_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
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
End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 1

                    If T1(2).Enabled Then
                        T1(2).SetFocus
                    End If

                Case 2

                    If T1(0).Enabled Then
                        T1(0).SetFocus
                    End If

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
  
    Set CatMultialmacenes = Nothing 'Quita el formulario de la memoria
  
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vAlmacenId = 0
  
    '  For xConta = cmbAlmacen.LBound To cmbAlmacen.UBound
    '      'cmbAlmacen(xConta).Text = ""
    '  Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = cmbAlmacen.LBound To cmbAlmacen.UBound
        cmbAlmacen(xConta).Enabled = Activar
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

    If pIndice = 0 Then 'Familia Genero
        vAlmacenId = 0
        xQuery = "Execute ComboAlmacenes"
    End If
  
    With cmbAlmacen(pIndice)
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
    
    LlenaCombo1 0
    cmbAlmacen(0).ListIndex = 0
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    If T1(0).Enabled Then
        T1(0).SetFocus
    End If

End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarUbicacion "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & vAlmacenId & ","
        xQuery = xQuery & "" & oUsuario.UsuarioId

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarUbicacion "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & vAlmacenId & ","
        xQuery = xQuery & oUsuario.UsuarioId

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If

    T1(2).Text = ""
    T1(2).SetFocus
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Anaquel"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If
        
    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Fila"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If
        
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Columna"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(2).SetFocus
        End If
        
    ElseIf (Len(Trim(cmbAlmacen(0).Text)) <= 0) Or (LCase(Trim(cmbAlmacen(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Almacén"
        cmbAlmacen(0).SetFocus
        
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pUbicacionId As Integer) As Boolean

    Dim vsQuery As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    vsQuery = "Execute VerificaExistenciaUbicacion "
    vsQuery = vsQuery & pUbicacionId & ", "
    vsQuery = vsQuery & "'" & T1(0).Text & "', "
    vsQuery = vsQuery & "'" & T1(1).Text & "', "
    vsQuery = vsQuery & "'" & T1(2).Text & "', "
    vsQuery = vsQuery & vAlmacenId

    Error = False
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de familia de prenda"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    Dim vnCont As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaCombo1 0 'Familia Género
    
    Error = False
    Call usersesion.Consulta("Execute BuscarUbicacion " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
        
            For vnCont = 0 To cmbAlmacen(0).ListCount - 1

                If .Fields("AlmacenId") = cmbAlmacen(0).ItemData(vnCont) Then cmbAlmacen(0).ListIndex = vnCont
            Next vnCont
            
            T1(0).Text = .Fields("Anaquel")
            T1(1).Text = .Fields("Fila")
            T1(2).Text = .Fields("Columna")
            vAlmacenId = .Fields("AlmacenId")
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
    
    If MsgBox("¿ Esta seguro(a) de eliminar la Ubicación ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarUbicacion " & oDatosCatalogo.RegistroId & ", " & oUsuario.UsuarioId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado la Ubicación", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

