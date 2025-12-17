VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_IMPUESTOS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Catalago de Impuestos"
   ClientHeight    =   8490
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11400
   Icon            =   "frmImpuestos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmImpuestos.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11400
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CheckBox Check1 
      Caption         =   "Activo"
      Height          =   195
      Left            =   3600
      TabIndex        =   26
      Top             =   1560
      Width           =   1215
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
      Left            =   4080
      MouseIcon       =   "frmImpuestos.frx":F185
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":F48F
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   2760
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   720
      Picture         =   "frmImpuestos.frx":F799
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   15
      Top             =   3720
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   5280
      MouseIcon       =   "frmImpuestos.frx":FC33
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":FF3D
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   4560
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   4560
      MouseIcon       =   "frmImpuestos.frx":1037F
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":10689
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   4560
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   3120
      MouseIcon       =   "frmImpuestos.frx":10ACB
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":10DD5
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   4560
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3840
      MouseIcon       =   "frmImpuestos.frx":11217
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":11521
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   4560
      Width           =   615
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   5280
      MouseIcon       =   "frmImpuestos.frx":11963
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":11C6D
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   2760
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   2880
      MouseIcon       =   "frmImpuestos.frx":12102
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":1240C
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Modificar un Registro"
      Top             =   3600
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmImpuestos.frx":12862
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":12B6C
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Agregar un Registro"
      Top             =   3600
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   1680
      MouseIcon       =   "frmImpuestos.frx":13006
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":13310
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Guardar un Registro"
      Top             =   3600
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   4080
      MouseIcon       =   "frmImpuestos.frx":137D7
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":13AE1
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Eliminar un Registro"
      Top             =   3600
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   5280
      MouseIcon       =   "frmImpuestos.frx":13F4D
      MousePointer    =   99  'Custom
      Picture         =   "frmImpuestos.frx":14257
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir de la Ventana"
      Top             =   3600
      Width           =   855
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      MaxLength       =   15
      TabIndex        =   4
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      MaxLength       =   50
      TabIndex        =   0
      Top             =   2040
      Width           =   3855
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1800
      MaxLength       =   5
      TabIndex        =   3
      Top             =   3000
      Width           =   855
   End
   Begin VB.TextBox Text11 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      MaxLength       =   50
      TabIndex        =   1
      Top             =   2520
      Width           =   3855
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   7200
      TabIndex        =   2
      Top             =   1560
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   -2147483648
      CalendarTitleBackColor=   -2147483627
      CalendarTitleForeColor=   -2147483648
      CalendarTrailingForeColor=   -2147483633
      Format          =   176619521
      CurrentDate     =   38503
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmImpuestos.frx":14561
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   18
      Top             =   8220
      Width           =   11400
      _ExtentX        =   20108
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
            Object.Width           =   14446
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:30 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   3000
      Picture         =   "frmImpuestos.frx":14795
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   17
      Top             =   3720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   1800
      Picture         =   "frmImpuestos.frx":14BEB
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   16
      Top             =   3720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      Height          =   255
      Left            =   480
      TabIndex        =   24
      Top             =   1560
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   480
      TabIndex        =   23
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Porcentaje IVA:"
      Height          =   255
      Left            =   480
      TabIndex        =   22
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Alta:"
      Height          =   255
      Left            =   6000
      TabIndex        =   21
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   2880
      TabIndex        =   20
      Top             =   1560
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción Impresa:"
      Height          =   495
      Left            =   480
      TabIndex        =   19
      Top             =   2520
      Width           =   975
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   360
      Picture         =   "frmImpuestos.frx":14EF5
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_IMPUESTOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE IMPUESTOS ********************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un impuesto
'             de la Base de datos en la tabla TImpuestos.
'
'Observaciones:
'
'Autor:
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando         As Command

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
    Set CATALOGO_DE_IMPUESTOS = Nothing
End Sub

Public Sub llenadatos()
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("ImpuestoId").value
    Text2 = mi_recordset("Descripcion").value
    Text11 = mi_recordset("DescripcionImpresa").value
    Text7 = mi_recordset("Porcentaje").value
    dt1 = mi_recordset("CreatedOn").value
    Check1.value = IIf(mi_recordset("Activo").value = "S", "1", "0")
    'Set Label12.DataSource = mi_recordset
    'Label12.DataField = "DesForr"
    'Label12 = Trim(Label12)
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen los impuestos en la bd
    Call usersesion.Consulta("Execute Consulta780", mi_conexion, mi_recordset, Error, False)
     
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
    Text1 = ""
    Text2 = ""
    Text7 = ""
    Text11 = ""
    dt1.value = Date
    Check1.value = 1
End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = False
    Text7.Locked = False
    Text11.Locked = False
    dt1.Enabled = True
    Check1.Enabled = True
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = True
    Text7.Locked = True
    Text11.Locked = True
    dt1.Enabled = False
    Check1.Enabled = False
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 15
    Text2.MaxLength = 50
    Text11.MaxLength = 50
    Text7.MaxLength = 5
End Sub

Public Sub DesactivaBotones()
    'Establecer los botones a cada control
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    '    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    'cmdInforme.Enabled = False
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
    '    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    'cmdInforme.Enabled = True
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
    '    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    'cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesModificar()
    'Establecer los botones a cada control
    Text1.Locked = True
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = True
    '    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = False
    'cmdInforme.Enabled = False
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
    '    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    'cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
      
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        HabilitaControles
        LimpiaControles
        Text1.SetFocus
        BotonesAgregar
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce una clave de impuesto", vbInformation + vbOKOnly
        Text1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione la descripcion del impuesto", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text11.Text = "" Then
        MsgBox "Proporcione la descripcion impresa del impuesto", vbInformation + vbOKOnly
        Text11.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text7.Text = "" Then
        MsgBox "Proporcione el porcentaje para el impuesto", vbInformation + vbOKOnly
        Text7.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf dt1 = "" Then
        MsgBox "Proporcione la fecha de alta", vbInformation + vbOKOnly
        dt1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else

        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si el impuesto ya esta dada de alta
            
            Error = False
            '            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Consulta781 " & Text1.Text & "", mi_conexion, mi_recordset, Error, False)
            
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "ImpuestoId"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label13 = "" Then
                
                'Datos a insertar
                
                Inserta = "Execute Agregar125 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Text11.Text & "',"
                Inserta = Inserta & "" & Text7.Text & ","
                Inserta = Inserta & "'" & IIf(Check1.value = 1, "S", "N") & "',"
                Inserta = Inserta & "'Administrador',"
                Inserta = Inserta & "'" & Format(dt1.value, "yyyymmdd") & "'"
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta el nuevo impuesto en la bd
                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                
                'Si el registro es mayor a cero, se hizo la insercion correctamente
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation, "Uniformes Altima"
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
            
            Actualiza = "Execute Actualizar164 "
            Actualiza = Actualiza & "" & Text1.Text & ","
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Text11.Text & "',"
            Actualiza = Actualiza & "" & Text7.Text & ","
            Actualiza = Actualiza & "'" & IIf(Check1.value = 1, "S", "N") & "',"
            Actualiza = Actualiza & "'Administrador',"
            Actualiza = Actualiza & "'" & Format(dt1.value, "yyyymmdd") & "'"
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza el impuesto en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
                SeCambio = 0
                'Text1.Text = ClaveAnterior
            End If
        End If
        
    End If
    
    'Hacer el armado General
    ArmadoGeneral
            
End Sub

Private Sub cmdModificar_Click()

    'Si el boton de modificar no dice Cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        'Se cambia de nombre este botón y la imagen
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
        'Se cambia de nombre este botón y la imagen
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un Registro"
        
        'Hacer el armado General
        ArmadoGeneral
        SeCambio = 0
        Text2.SetFocus
    End If

End Sub
    
Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Procedimiento para eliminar algun impuesto
        
        Elimina = "Execute Eliminar127 " & Text1 & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que elimina el impuesto en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        'Si el registro es mayor a cero, se hizo la insercion correctamente
        If registro > 0 Then
        
            MsgBox "El registro se ha eliminado", vbInformation, "Uniformes Altima"
        
        End If
        
        'Hacer el armado General
        ArmadoGeneral
    End If

End Sub

'Private Sub cmdinforme_Click()
'    If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'
'        Set objAccess = New Access.Application
'        On Error Resume Next
'        With objAccess
'        '.OpenCurrentDatabase ("\\Produccion2\BASE ALTIMA\ALTIMA EN UNIFORMES.mdb")
'        'ist10909 .OpenCurrentDatabase ("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb"), False
'        .OpenCurrentDatabase (Path_BD_Reportes), False
'        .Visible = False
'        .DoCmd.OpenReport "ITelas", acViewPreview
'        .DoCmd.Maximize
'        .Application.Visible = True
'        End With
'
'        'Liberamos la referencia
'        Set objAccess = Nothing
'
'    End If
'End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Private Sub cmdControles_Click(Index As Integer)
    'De acuerdo al control que se este seleccionando
    'Entra al procedimiento

    If Len(Text1.Text) = 0 Then

        Exit Sub

    End If

    If SeCambio = 0 Then
    
        MoverRegistro (Index)

        If mi_recordset.RecordCount > 0 Then llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
    
    Else
        SeCambio = 0
        Text1.Text = ClaveAnterior
    End If

End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    'Realiza la consulta buscando el impuesto & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    Call usersesion.Consulta("Execute Consulta782", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "ImpuestoId=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    'De acuerdo al botón
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

'Private Sub cmdBusquedaAvanzada_Click()
'Dim fBusqueda As BusquedaGral
'
'If SeCambio = 0 Then
'
'    Set fBusqueda = New BusquedaGral
'    'llama la pantalla del busqueda avanzada
'    NameConecction = 0
'    Query = "Select * FROM TImpuestos"
'    Call fBusqueda.Cargar(NameConecction, Query)
'
'    'Si se selecciono un cliente el valor debe ser diferente de cero
'    If NameConecction = "0" Or NameConecction = "" Then
'
'        If ClaveAnterior <> "" Then
'            Text1 = ClaveAnterior
'        End If
'
'    Else
'        'Realiza la consulta buscando el impuesto & _
'        de acuerdo a lo que esta escrito en el text1
'        Set mi_recordset = New ADODB.Recordset
'
'        Call usersesion.Consulta("Execute Consulta783 " & NameConecction & "", mi_conexion, mi_recordset, False, False)
'
'        'Si no esta el registro
'        If mi_recordset.BOF Then
'            MsgBox "El impuesto que busca no existe", vbCritical, "Uniformes Altima"
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'        Else
'            'si esta el registro, entra a los procedimiento
'            llenadatos
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'            'Se cambia de nombre este botón y la imagen
'            cmdModificar.Caption = "Cancelar"
'            cmdModificar.Picture = Picture3.Picture
'            cmdModificar.ToolTipText = "Cancelar"
'            'Cambiar las propiedades de los controles
'            BotonesModificar
'            HabilitaControles
'            Text1.Locked = True
'            Text2.SelLength = Len(Text2.Text)
'            Text2.SetFocus
'            'SeCambio = 0
'        End If
'    End If
'
'ElseIf SeCambio = 1 Then
'
'    'Si se selecciono un cliente el valor debe ser diferente de cero
'    If Text1 = "" Then
'        MsgBox "Introduce una Clave de Impuesto para realizar la búsqueda.", vbCritical, "Uniformes Altima"
'        'Text1.SetFocus
'    Else
'        'Realiza la consulta buscando el impuesto & _
'        de acuerdo a lo que esta escrito en el text1
'        Set mi_recordset = New ADODB.Recordset
'
'        Call usersesion.Consulta("Execute Consulta783 " & Text1 & "", mi_conexion, mi_recordset, False, False)
'
'        'Si no esta el registro
'        If mi_recordset.BOF Then
'            MsgBox "El impuesto que busca no existe", vbCritical, "Uniformes Altima"
'            Text1 = ClaveAnterior
'            SeCambio = 0
'            Text2.SetFocus
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'        Else
'            'si esta el registro, entra a los procedimiento
'            llenadatos
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'            'Se cambia de nombre este botón y la imagen
'            cmdModificar.Caption = "Cancelar"
'            cmdModificar.Picture = Picture3.Picture
'            cmdModificar.ToolTipText = "Cancelar"
'            'Cambiar las propiedades de los controles
'            BotonesModificar
'            HabilitaControles
'            Text1.Locked = True
'            Text2.SelLength = Len(Text2.Text)
'            Text2.SetFocus
'            'SeCambio = 0
'        End If
'    End If
'
'End If
'
'End Sub

Private Sub Text1_Click()

    If Text1 <> "" Then
        ClaveAnterior = Text1.Text
        SeCambio = 1
        '    Else
        '        ClaveAnterior = Text1.Text
        '        SeCambio = 0
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    
    If KeyAscii >= 48 And KeyAscii <= 57 Then
    Else
        KeyAscii = 0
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
    
    'CONVERTIR A MAYUSCULAS
    'KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)

    'CONVERTIR A MAYUSCULAS
    'KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub
