VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_PROCESOS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Maestro de Procesos"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   Picture         =   "procesos.frx":0000
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2880
      TabIndex        =   21
      Top             =   1800
      Width           =   1215
   End
   Begin VB.ComboBox CboOrigen 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   2880
      Style           =   2  'Dropdown List
      TabIndex        =   20
      Top             =   3960
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2880
      TabIndex        =   12
      Top             =   2880
      Width           =   2775
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   4440
      MouseIcon       =   "procesos.frx":146C3
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":149CD
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   3720
      MouseIcon       =   "procesos.frx":14E0F
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":15119
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2280
      MouseIcon       =   "procesos.frx":1555B
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":15865
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3000
      MouseIcon       =   "procesos.frx":15CA7
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":15FB1
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   4680
      Width           =   615
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   600
      Picture         =   "procesos.frx":163F3
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   7
      Top             =   3960
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   2880
      MouseIcon       =   "procesos.frx":16849
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":16B53
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6240
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "procesos.frx":16E5D
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":17167
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "procesos.frx":175D3
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":178DD
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar un Registro"
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "procesos.frx":17DA4
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":180AE
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Agregar un Registro"
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "procesos.frx":18548
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":18852
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Modificar un Registro"
      Top             =   3960
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   1680
      MouseIcon       =   "procesos.frx":18CA8
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":18FB2
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   6240
      Width           =   855
   End
   Begin VB.CommandButton cmdBusquedaAvanzada 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Busqueda Avanzada"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   480
      MouseIcon       =   "procesos.frx":19447
      MousePointer    =   99  'Custom
      Picture         =   "procesos.frx":19751
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6240
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "procesos.frx":19A5B
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   13
      Top             =   8220
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/09/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15293
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:29 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   600
      Picture         =   "procesos.frx":19C8F
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   15
      Top             =   1680
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   600
      Picture         =   "procesos.frx":1A129
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   14
      Top             =   2760
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Origen:"
      Height          =   255
      Left            =   1800
      TabIndex        =   19
      Top             =   3960
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Cve. Proceso:"
      Height          =   255
      Left            =   1800
      TabIndex        =   18
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   1800
      TabIndex        =   17
      Top             =   2880
      Width           =   975
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   4440
      TabIndex        =   16
      Top             =   1800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   360
      Picture         =   "procesos.frx":1A433
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_PROCESOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE PROCESOS ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar un proceso
'             de la Base de datos en la tabla TProcesos.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando         As Command

'ist151009 Dim mi_conexion As Connection
'ist151009 Dim mi_recordset As Recordset
Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim mi_parametro       As ADODB.Parameter

Dim Query              As String

Dim MAXIMO             As Integer

Private NameConecction As String

Public usersesion      As New Procesos

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim ClaveAnterior      As String, SeCambio As Integer

'ist151009
'Const Consulta = "SELECT  CveProceso" & _
'        ", DesProceso, Origen" & _
'        " FROM TProcesos" & _
'        " Order By CveProceso"
        
Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    Aplicar_skin Me
    
    CboOrigen.Clear
    CboOrigen.AddItem "Interno"
    CboOrigen.AddItem "Externo"
    
    Error = False
    'Establece la conexion con la bd
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    'Inicia Todo
    ArmadoGeneral
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_DE_PROCESOS = Nothing
End Sub

Public Sub llenadatos()
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("CveProceso").value
    Text2 = mi_recordset("DesProceso").value
    CboOrigen.Text = mi_recordset("Origen").value
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    'ist151009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)

    Call usersesion.Consulta("Execute Consulta385", mi_conexion, mi_recordset, Error, False)
     
    'Si hay registros
    If mi_recordset.RecordCount > 0 Then
        
        'Establecer la propiedad inicial a cada control
        InhabilitaControles
        TamañoControles
        BotonesInicial
        
        'Entrar al procedimiento
        LimpiaControles
        llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    Else
        'Si no hay registros en la bd
        mi_recordset.Close
        Set mi_recordset = Nothing
        'Entrar al procedimiento
        LimpiaControles
        InhabilitaControles
        TamañoControles
        BotonesSinDatos
    End If

End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    Text2.Text = ""
    'CboOrigen.Text = ""

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = True
    Text2.Locked = False
    CboOrigen.Locked = False

End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = True
    CboOrigen.Locked = True
    
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 5
    Text2.MaxLength = 40
End Sub

Public Sub DesactivaBotones()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = False
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesInicial()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdInforme.Enabled = True
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
End Sub

Public Sub BotonesAgregar()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
    
End Sub

Public Sub BotonesModificar()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesSinDatos()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        'Añadir nuevo registro
        'Consulta que selecciona el ultimo No. de Sastre & _
         y le suma uno para el nuevo numero
        Set mi_recordset = New ADODB.Recordset
    
        'ist151009
        '        Query = "SELECT MAX(CveProceso)+1 AS MAXIMO" & _
        '        " FROM TProcesos"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta386", mi_conexion, mi_recordset, False, False)
    
        Text1 = mi_recordset("MAXIMO").value
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        HabilitaControles
        LimpiaControles
        Text2.SetFocus
        BotonesAgregar
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce un numero de proceso", vbInformation + vbOKOnly
        Text1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione el Nombre del proceso", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    Else

        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            'ist151009
            '            ConsultaCriterio = "SELECT CveProceso" & _
            '                            " FROM TProcesos" & _
            '                            " WHERE CveProceso =" & Text1.Text & ""
            '
            Error = False
            '            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Consulta387 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "CveProceso"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label13 = "" Then
                
                'Datos a insertar
                
                'ist151009
                '                Inserta = "INSERT INTO TProcesos (CveProceso, DesProceso, Origen)" & _
                '                " VALUES(" & Text1.Text & ",'" & Text2.Text & "','" & CboOrigen.Text & "')"
                
                Inserta = "Execute Agregar64 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & CboOrigen.Text & "'"
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                
                'Si el registro es mayor a cero, se hizo la insercion correctamente
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation, "Uniformes Altima"
                    SeCambio = 0
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                End If

            Else
                'Ya existe
                MsgBox "El registro ya existe, no se puede guardar", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
            
        Else
            'En otro caso si el botón de Modificar esta editable
            'ist151009
            '            Actualiza = "Update TProcesos" & _
            '            " SET DesProceso ='" & Text2.Text & "'" & _
            '            ", Origen='" & CboOrigen.Text & "'" & _
            '            " WHERE CveProceso=" & Text1 & ""
            
            Actualiza = "Execute Actualizar64 "
            Actualiza = Actualiza & "" & Text1 & ","
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & CboOrigen.Text & "'"
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                SeCambio = 0
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If
        End If
        
    End If

    'Hacer el armado General
    ArmadoGeneral
    
End Sub

Private Sub cmdModificar_Click()

    'Si el boton modificar no dice Cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        'Se cambiar de nombre este botón y la imagen
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        BotonesModificar
        HabilitaControles
        Text2.SelLength = Len(Text2.Text)
        Text2.SetFocus
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un Registro"
        
        'Hacer el armado General
        ArmadoGeneral
        SeCambio = 0
        Text2.SetFocus
        
    End If

End Sub

Private Sub cmdBusquedaAvanzada_Click()

    Dim fBusqueda As BusquedaGral

    If SeCambio = 0 Then

        Set fBusqueda = New BusquedaGral
        'llama la pantalla del busqueda avanzada
        NameConecction = 0
        Query = "Select * FROM TProcesos"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
        Else
            Set mi_recordset = New ADODB.Recordset

            'ist151009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  CveProceso" & _
            '            ", DesProceso, Origen" & _
            '            " FROM TProcesos" & _
            '            " WHERE CveProceso=" & NameConecction & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta388 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Proceso que busca no existe", vbCritical, "Uniformes Altima"
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'si esta el registro, entra a los procedimiento
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Se cambia de nombre este botón y la imagen
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                'Cambiar las propiedades de los controles
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
                'SeCambio = 0
            End If
        End If
    
    ElseIf SeCambio = 1 Then
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If Text1 = "" Then
            MsgBox "Introduce un No. de Material para realizar la búsqueda.", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
        Else
        
            Set mi_recordset = New ADODB.Recordset

            'ist151009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  CveProceso" & _
            '            ", DesProceso, Origen" & _
            '            " FROM TProcesos" & _
            '            " WHERE CveProceso=" & Text1 & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta389 " & Text1, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Proceso que busca no existe", vbCritical, "Uniformes Altima"
                Text1 = ClaveAnterior
                SeCambio = 0
                Text2.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'si esta el registro, entra a los procedimiento
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                'Cambiar las propiedades de los controles
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
                'SeCambio = 0
            End If
        End If
    
    End If
    
End Sub

Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        'Datos a insertar
        'ist151009        Elimina = "DELETE FROM TProcesos WHERE CveProceso =" & Text1 & ""
        
        Elimina = "Execute Eliminar37 " & Text1
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        'Si el registro es mayor a cero, se hizo la insercion correctamente
        If registro > 0 Then
        
            MsgBox "El registro se ha eliminado", vbInformation, "Uniformes Altima"
        
        End If
        
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdinforme_Click()

    If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

        Set objAccess = New Access.Application

        On Error Resume Next

        With objAccess
            '.OpenCurrentDatabase ("\\Produccion2\BASE ALTIMA\ALTIMA EN UNIFORMES.mdb")
            'ist10909 .OpenCurrentDatabase ("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb"), False
            .OpenCurrentDatabase (Path_BD_Reportes), False
            .Visible = False
            .DoCmd.OpenReport "IProcesos", acViewPreview
            .DoCmd.Maximize
            .Application.Visible = True
        End With
        
        'Liberamos la referencia
        Set objAccess = Nothing

    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Private Sub cmdControles_Click(Index As Integer)
    'De acuerdo al control que se este seleccionando
    'Entra al procedimiento
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then llenadatos
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    'Realiza la consulta buscando el sastre & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    'ist151009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Consulta390", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "CveProceso=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    'De acuerdo al botón
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text1_Click()
    
    If Text1 <> "" Then
        ClaveAnterior = Text1.Text
        SeCambio = 1
        '    Else
        '        ClaveAnterior = Text1.Text
        '        SeCambio = 0
    End If
    
End Sub

Private Sub Text1_Validate(Cancel As Boolean)
    
    If Text1 <> "" Then
        
        SeCambio = 1
    Else
        
        SeCambio = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub
