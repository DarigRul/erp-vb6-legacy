VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form CATALOGO_DE_CORTE 
   Caption         =   "Catalogo de Cortadores"
   ClientHeight    =   8490
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11880
   Icon            =   "frmcortadores.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmcortadores.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2400
      TabIndex        =   23
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   2880
      MouseIcon       =   "frmcortadores.frx":C76B
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":CA75
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2160
      MouseIcon       =   "frmcortadores.frx":CEB7
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":D1C1
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   3600
      MouseIcon       =   "frmcortadores.frx":D603
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":D90D
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   4320
      MouseIcon       =   "frmcortadores.frx":DD4F
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":E059
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmcortadores.frx":E49B
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":E7A5
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Guardar un Registro"
      Top             =   3240
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmcortadores.frx":EC6C
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":EF76
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Agregar un Registro"
      Top             =   1920
      Width           =   855
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2400
      TabIndex        =   7
      Top             =   3000
      Width           =   3135
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   6120
      MouseIcon       =   "frmcortadores.frx":F410
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":F71A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir de la  Ventana"
      Top             =   4560
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   6120
      MouseIcon       =   "frmcortadores.frx":FA24
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":FD2E
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Eliminar un Registro"
      Top             =   1680
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmcortadores.frx":1019A
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":104A4
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Modificar un Registro"
      Top             =   4560
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   6120
      MouseIcon       =   "frmcortadores.frx":108FA
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":10C04
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   2640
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
      Left            =   6120
      MouseIcon       =   "frmcortadores.frx":11099
      MousePointer    =   99  'Custom
      Picture         =   "frmcortadores.frx":113A3
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3600
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmcortadores.frx":116AD
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   10
      Top             =   2040
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "frmcortadores.frx":11B47
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   11
      Top             =   3360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   360
      Picture         =   "frmcortadores.frx":11E51
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   12
      Top             =   4680
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmcortadores.frx":122A7
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   17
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
   Begin MSMask.MaskEdBox Text29 
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "HH.mm"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   0
      EndProperty
      Height          =   375
      Left            =   2400
      TabIndex        =   22
      Top             =   3960
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
      _Version        =   393216
      MaxLength       =   5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "hh:mm"
      Mask            =   "##:##"
      PromptChar      =   "_"
   End
   Begin VB.Label Label100 
      Caption         =   "Label100"
      Height          =   495
      Left            =   3120
      TabIndex        =   16
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
      Height          =   255
      Left            =   1200
      TabIndex        =   15
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Núm. Cortador:"
      Height          =   255
      Left            =   1200
      TabIndex        =   14
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Label31"
      Height          =   255
      Left            =   8520
      TabIndex        =   13
      Top             =   4080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   120
      Picture         =   "frmcortadores.frx":124DB
      Stretch         =   -1  'True
      Top             =   480
      Width           =   2025
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   8520
      TabIndex        =   1
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Comisión:"
      Height          =   255
      Left            =   1200
      TabIndex        =   0
      Top             =   3960
      Width           =   1455
   End
End
Attribute VB_Name = "CATALOGO_DE_CORTE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE AGENTES ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un agente de la
'             de la Base de datos en la tabla TAgentes.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function DestroyWindow Lib "user32" (ByVal hwnd As Long) As Long

Dim objAccess As Access.Application

Dim mi_comando         As Command

'ist131009 Dim mi_conexion As Connection
'ist131009 Dim mi_recordset As Recordset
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

'ist131009
'Const Consulta = "SELECT  NumCortador, NombreCortador, HoraInicioLab" & _
'        " FROM TCortadores ORDER BY NumCortador"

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
    Set CATALOGO_DE_CORTE = Nothing
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    
    'ist131009 Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Consulta240", mi_conexion, mi_recordset, Error, False)
     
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

Public Sub llenadatos()
    
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("NumCortador").value
    Text2 = mi_recordset("NombreCortador").value
    Text29 = FormatDateTime(mi_recordset("HoraInicioLab").value, vbShortTime)

End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    Text2.Text = ""
    Text29.Text = "07:00"
    
End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = True
    Text2.Locked = False
    Text29.Enabled = True

End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = True
    Text29.Enabled = False
    
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 3
    Text2.MaxLength = 30
    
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
        Text1.Text = ""
        'Añadir nuevo registro
        'Consulta para traer el ultimo numero & _
         que esta dado de alta y sumar uno mas
        Set mi_recordset = New ADODB.Recordset
    
        'ist131009
        '        Query = "SELECT MAX(NumCortador)+1 AS MAXIMO FROM TCortadores"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta242", mi_conexion, mi_recordset, False, False)
        
        If IsNull(mi_recordset("MAXIMO").value) Then
            Text1 = 1
        Else
            Text1 = mi_recordset("MAXIMO").value
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        
        HabilitaControles
        LimpiaControles
        Text2.SetFocus
        BotonesAgregar
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text1.Text = ""
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()
    
    If Text2.Text = "" Then
        MsgBox "Proporcione El Nombre del Cortador", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text29.Text = "__:__" Then
        MsgBox "Proporcione la hora de Inicio de Labores", vbInformation + vbOKOnly
        Text29.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else
        
        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            'ist131009
            '            ConsultaCriterio = "SELECT NumCortador" & _
            '                        " FROM TCortadores" & _
            '                        " WHERE NumCortador =" & Text1.Text & ""
                       
            Error = False
            'ist131009            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Consulta243 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label100.DataSource = mi_recordset
            Label100.DataField = "NumCortador"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label100 = "" Then
                
                'Datos a insertar
                'ist131009
                '               Inserta = "INSERT INTO TCortadores(NumCortador, NombreCortador, HoraInicioLab)" & _
                '                " VALUES(" & Text1.Text & ",'" & Text2.Text & "',#" & Text29.Text & "#)"
                
                Inserta = "Execute Agregar43 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Format(Text29.Text, "hh:mm:ss") & "'"
                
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
                MsgBox "El Cortador ya existe, no se puede guardar", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
            
        Else
            'En otro caso si el botón de Modificar esta editable
            
            'ist131009
            '            Actualiza = "Update TCortadores SET NombreCortador = '" & Text2.Text & "'" & _
            '            ", HoraInicioLab= #" & Text29.Text & "#" & _
            '            " WHERE NumCortador = " & Text1 & ""
            
            Actualiza = "Execute Actualizar48 "
            Actualiza = Actualiza & "" & Text1 & ","
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Format(Text29.Text, "hh:mm:ss") & "'"
            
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
    
    Text1.Text = ""
    'Hacer el armado General
    ArmadoGeneral
    
End Sub

Private Sub cmdModificar_Click()

    'Si el botón de modificar no dice cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        'Se cambiar de nombre este botón y la imagen
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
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
        Text1.Text = ""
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
        Query = "Select * FROM TCortadores"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
        Else
            'Consulta para saber si Existe el Cliente
            Set mi_recordset = New ADODB.Recordset

            'ist131009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  NumCortador, NombreCortador, HoraInicioLab" & _
            '            " FROM TCortadores WHERE NumCortador=" & NameConecction & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta244 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Cortador que busca no existe", vbCritical, "Uniformes Altima"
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
            MsgBox "Introduce una Clave de Tela para realizar la búsqueda.", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
        Else
        
            Set mi_recordset = New ADODB.Recordset

            'ist131009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  NumCortador, NombreCortador, HoraInicioLab" & _
            '            " FROM TCortadores WHERE NumCortador=" & Text1 & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta245 " & Text1, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Cortador que busca no existe", vbCritical, "Uniformes Altima"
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
        'ist131009
        '        Elimina = "DELETE FROM TCortadores WHERE NumCortador = " & Text1 & ""
        
        Elimina = "Execute Eliminar25 " & Text1 & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        'Si el registro es mayor a cero, se hizo la insercion correctamente
        If registro > 0 Then
        
            MsgBox "El registro se ha eliminado", vbInformation, "Uniformes Altima"
        
        End If

        Text1 = ""
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdinforme_Click()
    '    If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    '
    '        Set objAccess = New Access.Application
    '        On Error Resume Next
    '        With objAccess
    '        '.OpenCurrentDatabase ("\\Produccion2\BASE ALTIMA\ALTIMA EN UNIFORMES.mdb")
    '        .OpenCurrentDatabase ("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb"), False
    '        .Visible = False
    '        .DoCmd.OpenReport "ICortadores", acViewPreview
    '        .DoCmd.Maximize
    '        .Application.Visible = True
    '        End With
    '
    '        'Liberamos la referencia
    '        Set objAccess = Nothing
    '
    '    End If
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
    
    'Realiza la consulta buscando la CveTela & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    
    'ist131009
    '    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    
    Call usersesion.Consulta("Execute Consulta246", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "NumCortador=" & Trim(Text1.Text) & ""
    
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

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

'Private Sub Text29_KeyPress(KeyAscii As Integer)
'    Dim car As String * 1
'    car = Chr(KeyAscii)
'    If KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
'    Else
'     KeyAscii = 0
'    End If
'End Sub

Private Sub Text29_Validate(KeepFocus As Boolean)

    Dim Hora  As String, minutos As String, temp As String

    Dim hora1 As Integer, minutos1 As Integer
    
    If Text29 <> "__:__" Then

        'Se valida la hora
        Hora = Mid(Text29, 1, 2)

        If Hora = "__" Then

            MsgBox "Escribe una hora", vbCritical, "Uniformes Altima"
            KeepFocus = True

            Exit Sub

        Else

            If Mid(Hora, 2, 2) = "_" Then
                Hora = "0" & Mid(Hora, 1, 1)
                hora1 = Hora

                If hora1 < 0 Or hora1 > 24 Then

                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
                    KeepFocus = True

                    Exit Sub

                Else

                    Hora = Hora & Mid(Text29, 3, Len(Text29))
                    Text29 = Hora

                End If

            Else
                Hora = Replace(Hora, "_", "0")
                hora1 = Hora

                If hora1 < 0 Or hora1 >= 24 Then

                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
                    KeepFocus = True
                    
                    Exit Sub

                Else

                    Hora = Hora & Mid(Text29, 3, Len(Text29))
                    Text29 = Hora

                End If

            End If

        End If

        'Se validan los minutos
        minutos = Mid(Text29, 4, 2)

        If minutos = "__" Then

            minutos = Replace(minutos, "_", "0")
            Hora = Mid(Text29, 1, 3) & minutos
            Text29 = Hora

        Else

            If Mid(minutos, 2, 2) = "_" Then

                minutos = "0" & Mid(minutos, 1, 1)

                minutos1 = minutos

                If minutos1 < 0 Or minutos1 > 59 Then
                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
                    KeepFocus = True
                    
                    Exit Sub

                Else
                    Hora = Mid(Text29, 1, 3) & minutos
                    Text29 = Hora
                End If

            Else

                minutos = Replace(minutos, "_", "0")

                minutos1 = minutos

                If minutos1 < 0 Or minutos1 > 59 Then
                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
                    KeepFocus = True
                    
                    Exit Sub

                Else
                    Hora = Mid(Text29, 1, 3) & minutos
                    Text29 = Hora
                End If

            End If
        End If

    Else
        Text29 = "07:00"
    End If

End Sub
