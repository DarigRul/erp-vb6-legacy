VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CatUsuarios 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catálogo de Precios"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10890
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   10890
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   " Procesos Autorizados "
      Height          =   2835
      Left            =   180
      TabIndex        =   14
      Top             =   3000
      Width           =   5055
      Begin VB.ListBox LstProcesos 
         Height          =   2310
         Left            =   180
         Style           =   1  'Checkbox
         TabIndex        =   15
         Top             =   360
         Width           =   4725
      End
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CatUsuarios.frx":0000
      Left            =   1500
      List            =   "CatUsuarios.frx":0002
      TabIndex        =   12
      Top             =   1560
      Width           =   4035
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Solicitar y almacenar nueva clave de acceso"
      Height          =   255
      Left            =   180
      TabIndex        =   11
      Top             =   2100
      Width           =   4575
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Permitir editar pedido cerrado por el depto. de expedientes"
      Height          =   255
      Left            =   180
      TabIndex        =   10
      Top             =   2520
      Width           =   4575
   End
   Begin VB.Frame Frame1 
      Caption         =   " Permisos del Sistema"
      Height          =   6795
      Left            =   5700
      TabIndex        =   8
      Top             =   120
      Width           =   5055
      Begin MSComctlLib.TreeView TreeView1 
         Height          =   6315
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   360
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   11139
         _Version        =   393217
         HideSelection   =   0   'False
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         Checkboxes      =   -1  'True
         FullRowSelect   =   -1  'True
         BorderStyle     =   1
         Appearance      =   1
      End
   End
   Begin VB.TextBox T1 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   2
      Left            =   1500
      MaxLength       =   10
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   1080
      Width           =   4000
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1500
      MaxLength       =   50
      TabIndex        =   1
      Top             =   600
      Width           =   4000
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1500
      MaxLength       =   30
      TabIndex        =   0
      Top             =   120
      Width           =   4000
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3255
      MouseIcon       =   "CatUsuarios.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "CatUsuarios.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6000
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2085
      MouseIcon       =   "CatUsuarios.frx":0FD8
      MousePointer    =   99  'Custom
      Picture         =   "CatUsuarios.frx":12E2
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6000
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   6060
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   10890
      DesignHeight    =   7065
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "CatUsuarios.frx":1FAC
      Top             =   6060
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Departamento"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   1560
      Width           =   1005
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Acceso"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   7
      Top             =   1140
      Width           =   1215
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre Completo"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   6
      Top             =   660
      Width           =   1260
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   180
      Width           =   900
   End
End
Attribute VB_Name = "CatUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatUsuarios
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 19/05/2011
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un usuario seleccionado de la lista de usuarios.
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

Dim usersesion          As New Procesos

Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim Query               As String

Dim mi_comando          As Command

Dim Error               As Boolean

Dim registro            As Integer

Dim xConta              As Integer

Dim xConta1             As Integer

Dim XEmpresaId          As Integer

Dim xModuloId()         As Integer

Dim xSeleccionoPermisos As Boolean

Dim vDepartamentoId     As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Departamento
        vDepartamentoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub LstProcesos_ItemCheck(Item As Integer)

    Dim vnCont   As Integer

    Dim vbActivo As Boolean
  
    If Item = 0 Then
        vbActivo = LstProcesos.Selected(0)

        For vnCont = 1 To LstProcesos.ListCount - 1
            LstProcesos.Selected(vnCont) = vbActivo
        Next vnCont

    Else
        vbActivo = True

        For vnCont = 1 To LstProcesos.ListCount - 1

            If Not (LstProcesos.Selected(vnCont)) Then
                vbActivo = False

                Exit For

            End If

        Next vnCont

        LstProcesos.Selected(0) = vbActivo
    End If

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

                Case 0 To 1
                    T1(Index + 1).SetFocus

                Case 2
                    T1(0).SetFocus
            End Select
    End Select

End Sub

Private Sub TreeView1_NodeCheck(Index As Integer, ByVal Node As MSComctlLib.Node)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    CheckHijos Node
    CheckPadres Node
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Selección listado permisos"
    Err.Clear
End Sub

Private Sub CheckHijos(nodeSource As Node)

    Dim nodeCurrent As Node

    Set nodeCurrent = nodeSource.Child

    Do While Not nodeCurrent Is Nothing

        If nodeSource.Checked Then
            nodeCurrent.Checked = True
        Else
            nodeCurrent.Checked = False
        End If

        CheckHijos nodeCurrent
        Set nodeCurrent = nodeCurrent.Next
    Loop

End Sub

Private Sub CheckPadres(nodeSource As Node)

    Dim nodeCurrent      As Node

    Dim boolAllChecked   As Boolean

    Dim boolAllUnchecked As Boolean

    If nodeSource = nodeSource.Root Then Exit Sub

    boolAllUnchecked = True
    boolAllChecked = True

    Set nodeCurrent = nodeSource.FirstSibling

    Do While Not nodeCurrent Is Nothing

        If nodeCurrent.Checked Then
            boolAllUnchecked = False
        Else
            boolAllChecked = False
        End If
        
        Set nodeCurrent = nodeCurrent.Next
    Loop

    If boolAllChecked Then
        If boolAllUnchecked = False Then
            nodeSource.Parent.Checked = True
        End If

    Else

        If boolAllUnchecked Then
            nodeSource.Parent.Checked = False
        Else
            nodeSource.Parent.Checked = True
        End If
    End If

    If nodeSource.Parent <> nodeSource.Root Then
        CheckPadres nodeSource.Parent
    End If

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
    ArmarListaPermisos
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
  
    Set CatUsuarios = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vDepartamentoId = 0
    xSeleccionoPermisos = False
    Check1.Enabled = False
    Check2.Enabled = False
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub ArmarListaPermisos()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim vAcceso      As Node

    Dim vPadre       As String

    Dim vHijo        As String

    Dim vDescripcion As String

    'Arma el árbol de permisos del sistema
    
    Error = False
    Call usersesion.Consulta("Execute BuscarModulos", mi_conexion, mi_recordset, Error, False)
    
    If Not mi_recordset.EOF Then

        Do While Not mi_recordset.EOF
            vPadre = mi_recordset.Fields("Padre")
            vHijo = mi_recordset.Fields("Hijo")
            vDescripcion = mi_recordset.Fields("Descripcion")
            
            If mi_recordset.Fields("ModuloId") = 0 Then
                Set vAcceso = TreeView1(0).Nodes.Add(, , vHijo, vDescripcion)
            Else
                Set vAcceso = TreeView1(0).Nodes.Add(vPadre, tvwChild, vHijo, vDescripcion)
            End If
            
            TreeView1(0).Nodes((TreeView1(0).Nodes.count)).Expanded = IIf(UCase(mi_recordset.Fields("Expandir")) = "S", True, False)
            TreeView1(0).Nodes((TreeView1(0).Nodes.count)).Tag = mi_recordset.Fields("ModuloId")
            
            mi_recordset.MoveNext
        Loop

    End If

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Armando lista de permisos"
    Err.Clear
End Sub

Private Sub ArmarListaProcesos()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Error = False
    Call usersesion.Consulta("Execute BuscarProcesos", mi_conexion, mi_recordset, Error, False)
    
    LstProcesos.Clear
    
    LstProcesos.AddItem "TODOS"
    LstProcesos.ItemData(LstProcesos.NewIndex) = 0
    
    Do While Not mi_recordset.EOF
        LstProcesos.AddItem mi_recordset("DesProceso").value
        LstProcesos.ItemData(LstProcesos.NewIndex) = mi_recordset.Fields("CveProceso")
        
        mi_recordset.MoveNext
    Loop

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Armando lista de procesos"
    Err.Clear
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    Check1.Enabled = Activar
    Check2.Enabled = Activar
  
    If oDatosCatalogo.Boton = "C" Then

        Select Case oDatosCatalogo.RegistroId

            Case 1, 2, 6
                LstProcesos.Enabled = False
        End Select

    Else
        LstProcesos.Enabled = Activar
    End If
  
    For xConta = T1.LBound To T1.UBound

        If xConta = 0 And oDatosCatalogo.Boton = "C" Then

            Select Case oDatosCatalogo.RegistroId

                Case 1, 2, 6
                    T1(xConta).Enabled = False
            End Select

        Else
            T1(xConta).Enabled = Activar
            T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
            T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        End If

    Next
  
    For xConta = TreeView1.LBound To TreeView1.UBound

        If oDatosCatalogo.Boton = "C" Then

            Select Case oDatosCatalogo.RegistroId

                Case 1, 2, 6
                    TreeView1(xConta).Enabled = False
            End Select

        Else
            TreeView1(xConta).Enabled = Activar
        End If

    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Familia Genero
        vDepartamentoId = 0
        xQuery = "Execute ComboDepartamentos"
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
    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"
    ArmarListaProcesos
    
    Controles1 True
    
    Check1.Enabled = True
    Check2.Enabled = True
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    T1(0).SetFocus
End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim xregistroId As Integer
    
    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then 'Agrega un usuario al catálogo
        xQuery = "Execute AgregarUsuario "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & IIf(Check2.value = 1, "S", "N") & "',"
        xQuery = xQuery & "" & vDepartamentoId & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & oDatosCatalogo.Usuario & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        xregistroId = registro
        guardarPermisos xregistroId
        guardarPermisosProcesos xregistroId
        
        'If registro > 0 Then
        MsgBox "Se ha agregado el registro", Box_Informacion
        'End If

    ElseIf oDatosCatalogo.Boton = "C" Then 'Modifica un usuario

        If oDatosCatalogo.RegistroId <> 1 Then
            guardarPermisos oDatosCatalogo.RegistroId
            guardarPermisosProcesos oDatosCatalogo.RegistroId
        End If
        
        xQuery = "Execute ActualizarUsuario "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & IIf(Check2.value = 1, "S", "N") & "',"
        xQuery = xQuery & "" & vDepartamentoId & ","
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

Private Sub guardarPermisos(pRegistroId As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    xQuery = "Execute EliminarPermisos " & pRegistroId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    'Guarda los permisos de acceso
    
    For xConta = 1 To TreeView1(0).Nodes.count

        If TreeView1(0).Nodes.Item(xConta).Checked Then
            If TreeView1(0).Nodes.Item(xConta).Tag <> 0 Then
                xQuery = "Execute AgregarPermisos "
                xQuery = xQuery & "" & pRegistroId & ","
                xQuery = xQuery & "" & TreeView1(0).Nodes.Item(xConta).Tag & ""
        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            End If
        End If

    Next

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Permisos de acceso"
    Err.Clear
End Sub

Private Sub guardarPermisosProcesos(pRegistroId As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    xQuery = "Execute EliminarPermisosProcesos " & pRegistroId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    'Guarda los permisos de procesos
        
    For xConta = 1 To LstProcesos.ListCount - 1

        If LstProcesos.Selected(xConta) Then
            If LstProcesos.ItemData(xConta) <> 0 Then
                xQuery = "Execute AgregarPermisosProcesos "
                xQuery = xQuery & "" & pRegistroId & ","
                xQuery = xQuery & "" & LstProcesos.ItemData(xConta) & ""
        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            End If
        End If

    Next
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Permisos de procesos"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Trim(T1(0).Text) = 0 Or Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Usuario"
        T1_GotFocus 0
        T1(0).SetFocus
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave de Acceso"
        T1_GotFocus 2
        T1(2).SetFocus
        '    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Departamento"
        '        Combo1(0).SetFocus
    
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaRegUsuario(0, Trim(T1(0).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el usuario"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaRegUsuario(oDatosCatalogo.RegistroId, Trim(T1(0).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el usuario"
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaRegClaveUsuario(0, Trim(T1(2).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe la clave de usuario"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaRegClaveUsuario(oDatosCatalogo.RegistroId, Trim(T1(2).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe la clave de usuario"
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaRegUsuario(pUsuarioId As Integer, _
                                      pUsuario As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaUsuario " & pUsuarioId & ",'" & pUsuario & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaRegUsuario = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de Usuario"
    Err.Clear
    ExistenciaRegUsuario = False
End Function

Private Function ExistenciaRegClaveUsuario(pUsuarioId As Integer, _
                                           pClave As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaClaveUsuario " & pUsuarioId & ",'" & pClave & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaRegClaveUsuario = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de clave de Usuario"
    Err.Clear
    ExistenciaRegClaveUsuario = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    LlenaCombo1 0 'Departamentos
    ArmarListaProcesos
    
    Error = False
    Call usersesion.Consulta("Execute BuscarUsuario " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            Combo1(0).Text = .Fields("Departamento")
            T1(0).Text = .Fields("Usuario")
            T1(1).Text = .Fields("NombreUsuario")
            T1(2).Text = .Fields("Clave")
            Check1.value = IIf(.Fields("EditarPedidoExp") = "S", 1, 0)
            Check2.value = IIf(.Fields("GrabarNuevaClave") = "S", 1, 0)
            vDepartamentoId = .Fields("DepartamentoId")
        End If

    End With

    'Muestra en pantalla los permisos asignados para el usuario seleccionado
    
    Error = False
    Call usersesion.Consulta("Execute BuscarPermisos " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)
    
    With mi_recordset

        Do While Not .EOF

            If .Fields("ModuloId") = 0 Then

                For xConta = 1 To TreeView1(0).Nodes.count
                    TreeView1(0).Nodes.Item(xConta).Checked = True
                Next

            Else

                For xConta = 1 To TreeView1(0).Nodes.count

                    If TreeView1(0).Nodes.Item(xConta).Tag = .Fields("ModuloId") Then
                        TreeView1(0).Nodes.Item(xConta).Checked = True
                    End If

                Next

            End If
        
            .MoveNext
        Loop

    End With
    
    'Muestra en pantalla los Procesos autorizados para el usuario seleccionado
    
    Error = False
    Call usersesion.Consulta("Execute BuscarProcesosAutorizados " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        Do While Not .EOF

            If .Fields("CveProceso") = 0 Then

                For xConta = 1 To LstProcesos.ListCount - 1
                    LstProcesos.Selected(xConta) = True
                Next

            Else

                For xConta = 1 To LstProcesos.ListCount - 1

                    If LstProcesos.ItemData(xConta) = .Fields("CveProceso") Then
                        LstProcesos.Selected(xConta) = True
                    End If

                Next

            End If
    
            .MoveNext
        Loop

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
    
    If MsgBox("¿ Esta seguro(a) de dar de baja el usuario ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute EliminarPermisos " & oDatosCatalogo.RegistroId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    xQuery = "Execute EliminarPermisosProcesos " & oDatosCatalogo.RegistroId
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    xQuery = "Execute EliminarUsuario " & oDatosCatalogo.RegistroId & ",'" & oDatosCatalogo.Usuario & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    If registro > 0 Then
        MsgBox "Se ha dado de baja el usuario", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

