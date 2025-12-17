VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatPresentaciones 
   ClientHeight    =   3945
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5220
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
   ScaleHeight     =   3945
   ScaleWidth      =   5220
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency txtTotal 
      Height          =   315
      Left            =   990
      TabIndex        =   12
      Top             =   2340
      Width           =   1665
      _Version        =   524288
      _ExtentX        =   2937
      _ExtentY        =   556
      _StockProps     =   253
      Text            =   "$0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      Value           =   0
   End
   Begin MSComCtl2.DTPicker Hora 
      Height          =   345
      Left            =   990
      TabIndex        =   11
      Top             =   1890
      Width           =   1665
      _ExtentX        =   2937
      _ExtentY        =   609
      _Version        =   393216
      CustomFormat    =   "HH:MM"
      Format          =   177537026
      CurrentDate     =   40781
   End
   Begin MSComCtl2.DTPicker Fecha 
      Height          =   315
      Left            =   990
      TabIndex        =   10
      Top             =   1470
      Width           =   2115
      _ExtentX        =   3731
      _ExtentY        =   556
      _Version        =   393216
      Format          =   177537025
      CurrentDate     =   40781
   End
   Begin VB.ComboBox cmbCliente 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      ItemData        =   "CatPresentaciones.frx":0000
      Left            =   990
      List            =   "CatPresentaciones.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   630
      Width           =   3975
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   990
      MaxLength       =   30
      TabIndex        =   3
      Top             =   1050
      Width           =   3975
   End
   Begin VB.ComboBox cmbAgente 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      ItemData        =   "CatPresentaciones.frx":0004
      Left            =   990
      List            =   "CatPresentaciones.frx":0006
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   210
      Width           =   3975
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   2685
      MouseIcon       =   "CatPresentaciones.frx":0008
      MousePointer    =   99  'Custom
      Picture         =   "CatPresentaciones.frx":0312
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2940
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   1500
      MouseIcon       =   "CatPresentaciones.frx":0FDC
      MousePointer    =   99  'Custom
      Picture         =   "CatPresentaciones.frx":12E6
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2940
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   750
      Top             =   3090
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5220
      DesignHeight    =   3945
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   210
      OleObjectBlob   =   "CatPresentaciones.frx":1FB0
      Top             =   3120
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   300
      TabIndex        =   13
      Top             =   2400
      Width           =   420
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   150
      TabIndex        =   9
      Top             =   660
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   150
      TabIndex        =   7
      Top             =   1080
      Width           =   570
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agente:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   150
      TabIndex        =   6
      Top             =   240
      Width           =   585
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1530
      Width           =   495
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   300
      TabIndex        =   4
      Top             =   1980
      Width           =   405
   End
End
Attribute VB_Name = "CatPresentaciones"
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

Dim vAgenteId    As Integer

Dim vClienteId   As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub cmbAgente_Click()
    vAgenteId = cmbAgente.ItemData(cmbAgente.ListIndex)
End Sub

Private Sub cmbCliente_Click()
    vClienteId = cmbCliente.ItemData(cmbCliente.ListIndex)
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
  
    Set CatPresentaciones = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vAgenteId = 0
    vClienteId = 0

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    cmbAgente.Enabled = Activar
    cmbCliente.Enabled = Activar
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaAgentes()
    vAgenteId = 0
    xQuery = "Execute ComboAgentes"
  
    With cmbAgente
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

Private Sub LlenaClientes()
    vClienteId = 0
    xQuery = "Execute ComboClientesId"
  
    With cmbCliente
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
    
    LlenaAgentes
    cmbAgente.ListIndex = 0
    
    LlenaClientes
    cmbCliente.ListIndex = 0
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    If T1(0).Enabled Then
        T1(0).SetFocus
    End If

End Sub

Private Sub guardar()

    Dim vsFecha As String
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If
    
    vsFecha = Mid$(Fecha.value, 7, 4) & Mid$(Fecha.value, 4, 2) & Mid$(Fecha.value, 1, 2)
    vsFecha = vsFecha & " " & Hora.Hour & ":" & Hora.Minute
    
    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarPresentacion "
        xQuery = xQuery & vAgenteId & ","
        xQuery = xQuery & vClienteId & ","
        xQuery = xQuery & "'" & Trim$(T1(0).Text) & "',"
        xQuery = xQuery & "'" & vsFecha & "',"
        xQuery = xQuery & txtTotal.value & ","
        xQuery = xQuery & oUsuario.UsuarioId

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
    
        xQuery = "Execute ActualizarPresentacion "
        xQuery = xQuery & vAgenteId & ","
        xQuery = xQuery & vClienteId & ","
        xQuery = xQuery & "'" & Trim$(T1(0).Text) & "',"
        xQuery = xQuery & "'" & vsFecha & "',"
        xQuery = xQuery & txtTotal.value & ","
        xQuery = xQuery & oUsuario.UsuarioId & ","
        xQuery = xQuery & oDatosCatalogo.RegistroId
    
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
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Modelo"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If
        
    ElseIf (Len(Trim(cmbAgente.Text)) <= 0) Or (LCase(Trim(cmbAgente.Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Agente"
        cmbAgente.SetFocus
        
    ElseIf (Len(Trim(cmbCliente.Text)) <= 0) Or (LCase(Trim(cmbCliente.Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Cliente"
        cmbCliente.SetFocus
        
    ElseIf txtTotal.value = 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Total"
        txtTotal.SetFocus
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Sub Consultar()

    Dim vnCont As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaAgentes
    LlenaClientes
    
    Error = False
    Call usersesion.Consulta("Execute BuscarPresentacion " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
        
            For vnCont = 0 To cmbAgente.ListCount - 1

                If .Fields("AgenteId") = cmbAgente.ItemData(vnCont) Then cmbAgente.ListIndex = vnCont
            Next vnCont
            
            For vnCont = 0 To cmbCliente.ListCount - 1

                If .Fields("ClienteId") = cmbCliente.ItemData(vnCont) Then cmbCliente.ListIndex = vnCont
            Next vnCont
            
            T1(0).Text = .Fields("Modelo")
            vAgenteId = .Fields("AgenteId")
            vClienteId = .Fields("ClienteId")
            
            Fecha.value = .Fields("Fecha")
            Hora.value = .Fields("Hora")
            txtTotal.value = .Fields("Total")
            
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
    
    If MsgBox("¿ Esta seguro(a) de eliminar la Presentación ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarPresentacion " & oDatosCatalogo.RegistroId & ", " & oUsuario.UsuarioId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado la Presentación", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

