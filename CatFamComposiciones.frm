VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CatFamComposiciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catálogo de Familias Composiciones"
   ClientHeight    =   3165
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6570
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3165
   ScaleWidth      =   6570
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstInstruccionesCuidado 
      Height          =   1410
      ItemData        =   "CatFamComposiciones.frx":0000
      Left            =   2250
      List            =   "CatFamComposiciones.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   5
      Top             =   690
      Width           =   4155
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   2220
      MaxLength       =   50
      TabIndex        =   3
      Top             =   180
      Width           =   3555
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3259
      MouseIcon       =   "CatFamComposiciones.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "CatFamComposiciones.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2081
      MouseIcon       =   "CatFamComposiciones.frx":0FD8
      MousePointer    =   99  'Custom
      Picture         =   "CatFamComposiciones.frx":12E2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2280
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   2340
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6570
      DesignHeight    =   3165
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "CatFamComposiciones.frx":1FAC
      Top             =   2340
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Instrucciones de Cuidado:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   720
      Width           =   1845
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Familia Composición"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CatFamComposiciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatFamComposiciones
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 23/02/2011
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una familia de composición seleccionada de la lista de familia de composiciones.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures :
'
'**************************************************************************************************************************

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

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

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
                
                Case 1
            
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
    
    Call LlenaInstruccionesCuidado
    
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
  
    Set CatFamComposiciones = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub Nuevo()
    Controles1 True
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    T1(0).SetFocus
End Sub

Private Sub guardar()

    Dim vnFamComposicionID          As Integer

    Dim vsListaInstruccionesCuidado As String

    Dim vnCont                      As Integer

    Dim vsQuery                     As String
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarFamComposicion "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & oDatosCatalogo.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarFamComposicion "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & oDatosCatalogo.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If
    
    'La variable "Registro", en los dos procedimientos almacenados anteriores _
     devuelve el Identity que se agregó o modificó.

    If registro > 0 Then
        vnFamComposicionID = registro

        If oDatosCatalogo.Boton = "C" Then
            vsQuery = "Exec EliminarICuidadosComposicion " & vnFamComposicionID
            Call usersesion.EliminarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
        End If
      
        For vnCont = 0 To lstInstruccionesCuidado.ListCount - 1

            If lstInstruccionesCuidado.Selected(vnCont) Then
                vsQuery = "Exec AgregarICuidadoComposicion " & vnFamComposicionID & ", " & lstInstruccionesCuidado.ItemData(vnCont)
                Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
            End If

        Next vnCont

    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion   As String

    Dim vnTotalSeleccion As Integer

    Dim vnCont           As Integer
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    vnTotalSeleccion = 0
    
    For vnCont = 0 To lstInstruccionesCuidado.ListCount - 1

        If lstInstruccionesCuidado.Selected(vnCont) Then vnTotalSeleccion = vnTotalSeleccion + 1
    Next vnCont
    
    If vnTotalSeleccion = 0 Then
        MsgBox "Es necesario seleccionar al menos una Instrucción de Cuidado", Box_Exclamacion, "Aviso"
        ValidaCampos = False

        Exit Function

    End If
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Composición"
        T1_GotFocus 1
        T1(0).SetFocus
        
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pFamComposicionId As Integer, _
                               pDescripcion As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaFamComposicion " & pFamComposicionId & ",'" & pDescripcion & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de familia de composición"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    
    Error = False
    Call usersesion.Consulta("Execute BuscarFamComposicion " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            T1(0).Text = .Fields("Descripcion")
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
    
    If MsgBox("¿ Esta seguro(a) de eliminar la familia de la composición ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarFamComposicion " & oDatosCatalogo.RegistroId & ",'" & oDatosCatalogo.Usuario & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado la familia de la composición", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub LlenaInstruccionesCuidado()

    Dim vsQuery As String

    Dim vnCont  As Integer
  
    vsQuery = "Exec ComboInstruccionesCuidado"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    lstInstruccionesCuidado.Clear
    '  lstInstruccionesCuidado.AddItem ("TODOS")
    '  lstInstruccionesCuidado.ItemData(lstInstruccionesCuidado.NewIndex) = 0
  
    Do While Not mi_recordset.EOF
        lstInstruccionesCuidado.AddItem (mi_recordset.Fields("Descripcion"))
        lstInstruccionesCuidado.ItemData(lstInstruccionesCuidado.NewIndex) = mi_recordset.Fields("InstruccionCuidadoID")
        mi_recordset.MoveNext
    Loop
  
    Set mi_recordset = Nothing
  
    If oDatosCatalogo.Boton = "C" Then
        vsQuery = "Exec ConsultaICuidadosComposicion " & oDatosCatalogo.RegistroId
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
    
        Do While Not mi_recordset.EOF

            For vnCont = 0 To lstInstruccionesCuidado.ListCount - 1

                If lstInstruccionesCuidado.ItemData(vnCont) = mi_recordset.Fields("InstruccionCuidadoID") Then lstInstruccionesCuidado.Selected(vnCont) = True
            Next vnCont

            mi_recordset.MoveNext
        Loop

    End If
  
    Set mi_recordset = Nothing
  
End Sub
