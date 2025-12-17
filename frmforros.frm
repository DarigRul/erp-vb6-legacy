VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_FORROS 
   Caption         =   "Catalago de Forros"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmforros.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "frmforros.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2640
      TabIndex        =   27
      Top             =   1440
      Width           =   1215
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   360
      Picture         =   "frmforros.frx":BC54
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   18
      Top             =   3840
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "frmforros.frx":C0AA
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   17
      Top             =   2640
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   480
      Picture         =   "frmforros.frx":C3B4
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   16
      Top             =   1680
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox Text6 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2640
      TabIndex        =   15
      Top             =   4320
      Width           =   1215
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2640
      TabIndex        =   14
      Top             =   3720
      Width           =   1215
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2640
      TabIndex        =   13
      Top             =   3120
      Width           =   1215
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2640
      TabIndex        =   12
      Top             =   2520
      Width           =   1695
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2640
      TabIndex        =   11
      Top             =   1920
      Width           =   3375
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   2640
      MouseIcon       =   "frmforros.frx":C84E
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":CB58
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6120
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "frmforros.frx":CE62
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":D16C
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Eliminar un Registro"
      Top             =   4920
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "frmforros.frx":D5D8
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":D8E2
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Guardar un Registro"
      Top             =   2520
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "frmforros.frx":DDA9
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":E0B3
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Agregar un Registro"
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "frmforros.frx":E54D
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":E857
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar un Registro"
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   1440
      MouseIcon       =   "frmforros.frx":ECAD
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":EFB7
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   6120
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3360
      MouseIcon       =   "frmforros.frx":F44C
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":F756
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2640
      MouseIcon       =   "frmforros.frx":FB98
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":FEA2
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   4080
      MouseIcon       =   "frmforros.frx":102E4
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":105EE
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   4800
      MouseIcon       =   "frmforros.frx":10A30
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":10D3A
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   4800
      Width           =   615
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
      Left            =   240
      MouseIcon       =   "frmforros.frx":1117C
      MousePointer    =   99  'Custom
      Picture         =   "frmforros.frx":11486
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6120
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmforros.frx":11790
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   19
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
            TextSave        =   "04:30 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   4080
      TabIndex        =   26
      Top             =   1200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Existencia:"
      Height          =   255
      Left            =   1320
      TabIndex        =   25
      Top             =   4320
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Costo Promedio:"
      Height          =   255
      Left            =   1320
      TabIndex        =   24
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho:"
      Height          =   255
      Left            =   1320
      TabIndex        =   23
      Top             =   3120
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Composición:"
      Height          =   255
      Left            =   1320
      TabIndex        =   22
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   1320
      TabIndex        =   21
      Top             =   1920
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      Height          =   255
      Left            =   1320
      TabIndex        =   20
      Top             =   1440
      Width           =   975
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   360
      Picture         =   "frmforros.frx":119C4
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_FORROS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE FORROS *******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un forro de la
'             de la Base de datos en la tabla TForros.
'
'Observaciones: No se podra eliminar el forro seleccionado si tiene registros
'               relacionados con la tabla de TTelas
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando         As Command

'ist141009 Dim mi_conexion As Connection
'ist141009 Dim mi_recordset As Recordset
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

'ist141009
'Const Consulta = "SELECT  F.CveForr, F.DesForr" & _
'        ", F.ComForr, F.AnchoForr, F.CosPromForr" & _
'        ", F.ExistenForr" & _
'        " FROM TForros as F" & _
'        " ORDER BY F.CveForr"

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
    Set CATALOGO_DE_FORROS = Nothing
End Sub

Public Sub llenadatos()
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("CveForr").value
    Text2 = mi_recordset("DesForr").value
    Text3 = mi_recordset("ComForr").value
    Text4 = mi_recordset("AnchoForr").value
    Text5 = mi_recordset("CosPromForr").value
    Text6 = mi_recordset("ExistenForr").value
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    'ist141009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Consulta261", mi_conexion, mi_recordset, Error, False)
     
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
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = False
    Text3.Locked = False
    Text4.Locked = False
    Text5.Locked = False
    Text6.Locked = False
End Sub

Public Sub InhabilitaControles()
    
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    Text2.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text5.Locked = True
    Text6.Locked = True
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 7
    Text2.MaxLength = 40
    Text3.MaxLength = 10
    Text4.MaxLength = 5
    Text5.MaxLength = 8
    Text6.MaxLength = 8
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
      
        'Se cambiar de nombre este botón y la imagen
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
        MsgBox "Introduce una clave de forro", vbInformation + vbOKOnly
        Text1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione la descripcion del forro", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text3.Text = "" Then
        MsgBox "Proporcione la composición del forro", vbInformation + vbOKOnly
        Text3.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else

        If Text4.Text = "" Then
            Text4.Text = "0"
        End If
        
        If Text5.Text = "" Then
            Text5.Text = 0
        End If
        
        If Text6.Text = "" Then
            Text6.Text = 0
        End If
        
        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            'ist141009
            '            ConsultaCriterio = "SELECT CveForr" & _
            '                                " FROM TForros WHERE CveForr = '" & Text1.Text & "'"
            '
            Error = False
            '            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Consulta262 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
            
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "CveForr"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label13 = "" Then
                
                'Datos a insertar
                'ist141009
                '                Inserta = "INSERT INTO TForros (CveForr, DesForr, ComForr, AnchoForr, CosPromForr, ExistenForr) VALUES('" & Text1.Text & "','" & Text2.Text & "','" & Text3.Text & "'," & Text4.Text & "," & Text5.Text & "," & Text6.Text & ")"
                
                Inserta = "Execute Agregar49 "
                Inserta = Inserta & "'" & Text1.Text & "',"
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Text3.Text & "',"
                Inserta = Inserta & "" & Text4.Text & ","
                Inserta = Inserta & "" & Text5.Text & ","
                Inserta = Inserta & "" & Text6.Text & ""
                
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
            'ist141009
            '            Actualiza = "Update TForros SET DesForr = '" & Text2.Text & "', ComForr= '" & Text3.Text & "', AnchoForr= " & Text4.Text & " , CosPromForr= " & Text5.Text & ", ExistenForr= " & Text6.Text & " WHERE CveForr = '" & Text1 & "'"
            
            Actualiza = "Execute Actualizar49 "
            Actualiza = Actualiza & "'" & Text1 & "',"
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Text3.Text & "',"
            Actualiza = Actualiza & "" & Text4.Text & ","
            Actualiza = Actualiza & "" & Text5.Text & ","
            Actualiza = Actualiza & "" & Text6.Text & ""
            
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

    'Si el boton de modificar no dice Cancelar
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
        Query = "Select * FROM TForros"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
        Else
            'Consulta para saber si Existe el Cliente
            Set mi_recordset = New ADODB.Recordset

            'ist141009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  F.CveForr, F.DesForr" & _
            '            ", F.ComForr, F.AnchoForr, F.CosPromForr" & _
            '            ", F.ExistenForr" & _
            '            " FROM TForros as F" & _
            '            " WHERE F.CveForr='" & NameConecction & "'"
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta263 '" & NameConecction & "'", mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Forro que busca no existe", vbCritical, "Uniformes Altima"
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
            MsgBox "Introduce una Clave de forro para realizar la búsqueda.", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
        Else
        
            Set mi_recordset = New ADODB.Recordset

            'ist141009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  F.CveForr, F.DesForr" & _
            '            ", F.ComForr, F.AnchoForr, F.CosPromForr" & _
            '            ", F.ExistenForr" & _
            '            " FROM TForros as F" & _
            '            " WHERE F.CveForr='" & Text1 & "'"
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta264 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Forro que busca no existe", vbCritical, "Uniformes Altima"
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
        'ist141009
        '        Elimina = "DELETE FROM TForros WHERE CveForr = '" & Text1 & "'"
        
        Elimina = "Execute Eliminar26 '" & Text1 & "'"
        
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
            .OpenCurrentDatabase (Path_BD_Reportes), False
            .Visible = False
            .DoCmd.OpenReport "IForros", acViewPreview
            .DoCmd.Maximize
            .Application.Visible = True
        End With
        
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

    'Realiza la consulta buscando la CveTela & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    'ist141009    Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Consulta265", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "CveForr='" & Trim(Text1.Text) & "'"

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
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub
