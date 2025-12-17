VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_PZAS_TRAZO 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Catalogo de Piezas de Trazo"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmpzastrazo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmpzastrazo.frx":0ECA
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2760
      TabIndex        =   19
      Top             =   2040
      Width           =   1215
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   600
      Picture         =   "frmpzastrazo.frx":FD45
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   15
      Top             =   3960
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   11
      Top             =   3000
      Width           =   2175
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
      MouseIcon       =   "frmpzastrazo.frx":1019B
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":104A5
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   6240
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   1680
      MouseIcon       =   "frmpzastrazo.frx":107AF
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":10AB9
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   6240
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmpzastrazo.frx":10F4E
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":11258
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Modificar un Registro"
      Top             =   3840
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmpzastrazo.frx":116AE
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":119B8
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Agregar un Registro"
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmpzastrazo.frx":11E52
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":1215C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Guardar un Registro"
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmpzastrazo.frx":12623
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":1292D
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   2880
      MouseIcon       =   "frmpzastrazo.frx":12D99
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":130A3
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6240
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3000
      MouseIcon       =   "frmpzastrazo.frx":133AD
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":136B7
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2280
      MouseIcon       =   "frmpzastrazo.frx":13AF9
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":13E03
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   3720
      MouseIcon       =   "frmpzastrazo.frx":14245
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":1454F
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   4080
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   4440
      MouseIcon       =   "frmpzastrazo.frx":14991
      MousePointer    =   99  'Custom
      Picture         =   "frmpzastrazo.frx":14C9B
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   4080
      Width           =   615
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmpzastrazo.frx":150DD
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   12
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
      Left            =   720
      Picture         =   "frmpzastrazo.frx":15311
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   13
      Top             =   1560
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   600
      Picture         =   "frmpzastrazo.frx":157AB
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   14
      Top             =   2760
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      Height          =   255
      Left            =   1680
      TabIndex        =   18
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   1680
      TabIndex        =   17
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   4080
      TabIndex        =   16
      Top             =   2040
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   360
      Picture         =   "frmpzastrazo.frx":15AB5
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_PZAS_TRAZO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE PZASTRAZO ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar una pza. de trazo
'             de la Base de datos en la tabla TPzasTrazo.
'
'Observaciones: No se podra eliminar la pza de trazo seleccionado si tiene registros
'               relacionados con la tabla de TPrendas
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

Private NameConecction As String

Dim Query              As String

Dim MAXIMO             As Integer

Public usersesion      As New Procesos

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim ClaveAnterior      As String, SeCambio As Integer

'ist151009
'Const Consulta = "SELECT  NumPza, DesPza" & _
'                " FROM TPzasTrazo" & _
'                " ORDER BY NumPza"

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    Aplicar_skin Me
    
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
    Set CATALOGO_DE_PZAS_TRAZO = Nothing
End Sub

Public Sub llenadatos()
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("NumPza").value
    Text2 = mi_recordset("DesPza").value
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    'ist151009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Consulta379", mi_conexion, mi_recordset, Error, False)
     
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

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = True
    Text2.Locked = False
    
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = True
    
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 4
    Text2.MaxLength = 20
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
        'Consulta que selecciona el ultimo No. de Pza de Trazo & _
         y le suma uno para el nuevo numero
        Set mi_recordset = New ADODB.Recordset
    
        'ist151009
        '        Query = "SELECT MAX(NumPza)+1 AS MAXIMO FROM TPzasTrazo"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta380", mi_conexion, mi_recordset, False, False)
    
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
        MsgBox "Introduce una pieza de trazo", vbInformation + vbOKOnly
        Text1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione la descripcion de la pieza de trazo", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    Else

        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            'ist151009
            '            ConsultaCriterio = "SELECT NumPza" & _
            '                            " FROM TPzasTrazo" & _
            '                            " WHERE NumPza = " & Text1.Text & ""
            '
            Error = False
            '            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Consulta381 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "NumPza"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label13 = "" Then
                
                'Datos a insertar
                'ist151009
                '                Inserta = "INSERT INTO TPzasTrazo (NumPza, DesPza) VALUES(" & Text1.Text & ",'" & Text2.Text & "')"
                
                Inserta = "Execute Agregar63 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "'"
                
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
            '            Actualiza = "Update TPzasTrazo SET DesPza = '" & Text2.Text & "' WHERE NumPza = " & Text1 & ""
            
            Actualiza = "Execute Actualizar63 "
            Actualiza = Actualiza & "" & Text1 & ","
            Actualiza = Actualiza & "'" & Text2.Text & "'"
            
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
        'Se cambiar de nombre este botón y la imagen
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
        Query = "Select * FROM TPzasTrazo"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
        Else
            'Realiza la consulta buscando la pza de trazo & _
             de acuerdo a lo que esta escrito en el text1
            Set mi_recordset = New ADODB.Recordset
    
            'ist151009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  NumPza, DesPza FROM TPzasTrazo" & _
            '            " WHERE NumPza=" & NameConecction & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta382 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "La pieza de trazo que busca no existe", vbCritical, "Uniformes Altima"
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
    
            'Realiza la consulta buscando la pza de trazo & _
             de acuerdo a lo que esta escrito en el text1
        
            Set mi_recordset = New ADODB.Recordset
    
            'ist151009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  NumPza, DesPza FROM TPzasTrazo" & _
            '            " WHERE NumPza=" & Text1 & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta383 " & Text1, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "La pieza de trazo que busca no existe", vbCritical, "Uniformes Altima"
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
    
    End If

End Sub

Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
        'Datos a insertar
        
        'ist151009        Elimina = "DELETE FROM TPzasTrazo WHERE NumPza = " & Text1 & ""

        Elimina = "Execute Eliminar36 " & Text1
        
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
            .DoCmd.OpenReport "IPzasTrazo", acViewPreview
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
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    'Realiza la consulta buscando la pza de trazo & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    'ist151009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)

    Call usersesion.Consulta("Execute Consulta384", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "NumPza=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    'De acuerdo al botón
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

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

Private Sub Text1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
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
