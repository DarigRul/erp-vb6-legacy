VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CatGerentes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catálogo de Gerentes"
   ClientHeight    =   3960
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4050
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3960
   ScaleWidth      =   4050
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   3
      Left            =   1920
      MaxLength       =   100
      PasswordChar    =   "*"
      TabIndex        =   10
      Top             =   1500
      Width           =   1815
   End
   Begin VB.TextBox T1 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   2
      Left            =   1920
      MaxLength       =   100
      PasswordChar    =   "*"
      TabIndex        =   8
      Top             =   1080
      Width           =   1815
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   840
      MaxLength       =   100
      TabIndex        =   6
      Top             =   240
      Width           =   2895
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   840
      MaxLength       =   50
      TabIndex        =   4
      Top             =   660
      Width           =   2895
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CatGerentes.frx":0000
      Left            =   1320
      List            =   "CatGerentes.frx":0002
      TabIndex        =   0
      Top             =   2340
      Width           =   2415
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   2183
      MouseIcon       =   "CatGerentes.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "CatGerentes.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3060
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   1013
      MouseIcon       =   "CatGerentes.frx":0FD8
      MousePointer    =   99  'Custom
      Picture         =   "CatGerentes.frx":12E2
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3060
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   135
      Top             =   2040
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4050
      DesignHeight    =   3960
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   735
      OleObjectBlob   =   "CatGerentes.frx":1FAC
      Top             =   2040
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Confirma Clave"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   600
      TabIndex        =   11
      Top             =   1560
      Width           =   1065
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Autorización"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   1140
      Width           =   1770
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   7
      Top             =   300
      Width           =   675
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Puesto"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   675
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario al que pertenece"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1380
      TabIndex        =   3
      Top             =   2040
      Width           =   2265
   End
End
Attribute VB_Name = "CatGerentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatGerentes
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- :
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

Dim vUsuarioId   As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Forro
        vUsuarioId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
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

                Case 0 To 2

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 3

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
  
    Set CatGerentes = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vUsuarioId = 0
  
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
  
    'T1(0).Locked = IIf(oDatosCatalogo.Boton = "N", False, True)
    T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Usuarios
        vUsuarioId = 0
        xQuery = "Execute ComboUsuarios"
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
    
    'Usuarios
    
    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"
    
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

    If Not VerificaClaveAutorizacion Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarRegCMA "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & EncriptaCadena(Trim(T1(2).Text)) & "',"
        xQuery = xQuery & "" & vUsuarioId & ","
        'xQuery = xQuery & "" & oUsuario.UsuarioId & ","
        xQuery = xQuery & "'" & oUsuario.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarGerente "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & EncriptaCadena(Trim(T1(2).Text)) & "',"
        xQuery = xQuery & "" & vUsuarioId & ","
        'xQuery = xQuery & "" & oUsuario.UsuarioId & ","
        xQuery = xQuery & "'" & oUsuario.Usuario & "'"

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

    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Nombre"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If

    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave de Autorización"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(2).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Usuario"
        Combo1(0).SetFocus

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

Private Function ExistenciaReg(pGerenteId As Integer, pNombreGerente As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaGerente " & pGerenteId & ",'" & pNombreGerente & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de gerente"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaCombo1 0 'Usuarios
    
    Error = False
    Call usersesion.Consulta("Execute BuscarGerente " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            Combo1(0).Text = .Fields("Usuario")
            vUsuarioId = .Fields("UsuarioId")
            
            T1(0).Text = .Fields("NombreGerente")
            T1(1).Text = .Fields("Puesto")
            T1(2).Text = DesencriptaCadena(.Fields("CveAutorizacion"))
            T1(3).Text = T1(2).Text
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

    If MsgBox("¿ Esta seguro(a) de eliminar al gerente ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute EliminarGerente " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ",'" & oUsuario.Usuario & "'"

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha eliminado el gerente", Box_Informacion
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Function VerificaClaveAutorizacion() As Boolean

    Dim vsCadenaDesencriptada As String
  
    VerificaClaveAutorizacion = True
  
    If Trim(T1(2).Text) <> Trim(T1(3).Text) Then
        MsgBox "Es diferente la clave de autorización y la de confirmación", Box_Exclamacion, "Verificación de clave de autorización"
        T1(2).SetFocus
        VerificaClaveAutorizacion = False

        Exit Function

    End If
  
    '*********************************************************************************************************
    
    xQuery = "Execute ListadoGerentes"
    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, True)

    Do While Not mi_recordset.EOF
        vsCadenaDesencriptada = DesencriptaCadena(mi_recordset.Fields("CveAutorizacion"))
        
        If oDatosCatalogo.Boton = "N" Then
            If vsCadenaDesencriptada = Trim(T1(2).Text) Then
                MsgBox "La Clave de Autorización ya existe" & vbCrLf & vbCrLf & "Escribe otra Clave de Autorización", Box_Exclamacion, "Verificación de clave de autorización"
                T1(2).Text = "": T1(3).Text = "": T1(2).SetFocus
                VerificaClaveAutorizacion = False

                Exit Do

            End If

        ElseIf oDatosCatalogo.Boton = "C" Then

            If mi_recordset.Fields("GerenteId") <> oDatosCatalogo.RegistroId And vsCadenaDesencriptada = Trim(T1(2).Text) Then
                MsgBox "La Clave de Autorización ya existe" & vbCrLf & vbCrLf & "Escribe otra Clave de Autorización", Box_Exclamacion, "Verificación de clave de autorización"
                T1(2).Text = "": T1(3).Text = "": T1(2).SetFocus
                VerificaClaveAutorizacion = False

                Exit Do

            End If
        End If
    
        mi_recordset.MoveNext
    Loop

End Function

