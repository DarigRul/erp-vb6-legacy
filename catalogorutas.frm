VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_RUTAS 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Maestro de rutas de Producción"
   ClientHeight    =   8490
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11880
   Icon            =   "catalogorutas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "catalogorutas.frx":9F8A
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   3360
      TabIndex        =   29
      Top             =   1560
      Width           =   735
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
      MouseIcon       =   "catalogorutas.frx":158D4
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":15BDE
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   4680
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "catalogorutas.frx":15EE8
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":161F2
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6840
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "catalogorutas.frx":164FC
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":16806
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Guardar un Registro"
      Top             =   2520
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "catalogorutas.frx":16CCD
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":16FD7
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Agregar un Registro"
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "catalogorutas.frx":17471
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":1777B
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Modificar un Registro"
      Top             =   3600
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3240
      MouseIcon       =   "catalogorutas.frx":17BD1
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":17EDB
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2520
      MouseIcon       =   "catalogorutas.frx":1831D
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":18627
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   3960
      MouseIcon       =   "catalogorutas.frx":18A69
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":18D73
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   4680
      MouseIcon       =   "catalogorutas.frx":191B5
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":194BF
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   6960
      Width           =   615
   End
   Begin VB.ComboBox ComboProcesos 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "catalogorutas.frx":19901
      Left            =   1920
      List            =   "catalogorutas.frx":1992F
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2400
      Width           =   1935
   End
   Begin VB.CommandButton cmdDelProc 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Quitar de la lista."
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5040
      MouseIcon       =   "catalogorutas.frx":199B9
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdAddProc 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Agregar a la lista."
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3960
      MouseIcon       =   "catalogorutas.frx":19CC3
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   480
      MouseIcon       =   "catalogorutas.frx":19FCD
      MousePointer    =   99  'Custom
      Picture         =   "catalogorutas.frx":1A2D7
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   5760
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid Grid2 
      Height          =   855
      Left            =   2280
      TabIndex        =   12
      Top             =   5400
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   1508
      _Version        =   393216
      Rows            =   3
      BackColor       =   -2147483648
      BackColorFixed  =   -2147483648
      BackColorSel    =   16576
      BackColorBkg    =   -2147483648
      AllowBigSelection=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Bookman Old Style"
         Size            =   6.75
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSFlexGridLib.MSFlexGrid grid1 
      Height          =   3975
      Left            =   1920
      TabIndex        =   13
      Top             =   2880
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   7011
      _Version        =   393216
      BackColor       =   12632256
      ForeColor       =   -2147483642
      BackColorFixed  =   8421504
      BackColorSel    =   16576
      ForeColorSel    =   -2147483635
      BackColorBkg    =   14737632
      GridColor       =   16777215
      GridColorFixed  =   16777215
      AllowBigSelection=   0   'False
      HighLight       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "catalogorutas.frx":1A76C
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   16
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
            Object.Width           =   15769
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
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   600
      Picture         =   "catalogorutas.frx":1A9A0
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   15
      Top             =   2640
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   600
      Picture         =   "catalogorutas.frx":1ACAA
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   14
      Top             =   1560
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   720
      Picture         =   "catalogorutas.frx":1B144
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   27
      Top             =   3720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label100 
      Caption         =   "Label100"
      Height          =   375
      Left            =   5760
      TabIndex        =   28
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Procesos de la Ruta::"
      Height          =   255
      Left            =   1920
      TabIndex        =   25
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de la Ruta::"
      Height          =   255
      Left            =   1920
      TabIndex        =   24
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   255
      Left            =   5640
      TabIndex        =   23
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   255
      Left            =   5640
      TabIndex        =   22
      Top             =   3720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   255
      Left            =   5640
      TabIndex        =   21
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label6 
      Caption         =   "Label6"
      Height          =   255
      Left            =   5640
      TabIndex        =   20
      Top             =   4200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      Height          =   255
      Left            =   5640
      TabIndex        =   19
      Top             =   4440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   5640
      TabIndex        =   18
      Top             =   4680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      Height          =   255
      Left            =   5640
      TabIndex        =   17
      Top             =   4920
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   360
      Picture         =   "catalogorutas.frx":1B59A
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_RUTAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** CATALOGO DE LAS CLAVES DE RUTA *******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar una clave de Ruta de la
'             de la Base de datos en la tabla TRutaProd y TProcesos .
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez Correo:pablocastillo@hotmail.com
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando         As Command

'ist061009 Dim mi_conexion As Connection
'ist061009 Dim mi_recordset As Recordset
Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim Query              As String

Dim MAXIMO             As Integer

Dim paint              As Boolean

Dim conecta            As String

Dim filasdisponibles   As Integer

Dim FilaActual         As Integer

Private NameConecction As String

Public usersesion      As New Procesos

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim ClaveAnterior      As String, SeCambio As Integer

'ist061009
'Const Consulta = "SELECT CveRuta" & _
'        " FROM TRutaProd" & _
'        " WHERE CveRuta=1" & _
'        " ORDER BY CveRuta"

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
    Set CATALOGO_DE_RUTAS = Nothing
End Sub

Private Sub CabeceraGrid1()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminado
    Dim i As Integer

    With grid1
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 2                 ' Número de columnas, contando la cabecera
        .Rows = filasdisponibles    ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        
        For i = 1 To grid1.Cols - 1
            .TextMatrix(0, i) = Space(15) & "LISTA DE PROCESOS"
        Next
        
        .ColWidth(0) = 0      ' El ancho de la columna 0
        .ColWidth(1) = 3890
        
        'Centrar los datos que se vayan llenando en el grid2
        .ColAlignment(1) = 1
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
        .Redraw = True
           
    End With

End Sub

Private Sub CabeceraGrid2()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminado
    Dim i As Integer

    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 2                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        
        For i = 1 To grid1.Cols - 1
            .TextMatrix(0, i) = Space(50) & "LISTA DE PROCESOS" '"CANTIDAD"
        Next
            
        .ColWidth(0) = 0      ' El ancho de la columna 0
        .ColWidth(1) = 3000
        
        'Centrar los datos que se vayan llenando en el grid2
        .ColAlignment(1) = 1
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        .Redraw = True
    End With

End Sub

Public Sub CargaGrid1()

    'Se cargan los datos con los procesos.
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist061009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT RP.CveProceso, P.DesProceso" & _
    '            " FROM TRutaProd AS RP, TProcesos AS P" & _
    '            " WHERE RP.CveProceso=P.CveProceso" & _
    '            " AND RP.CveRuta=" & Text1 & "" & _
    '            " ORDER BY RP.CveRuta, RP.CveProceso"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaRuta " & Text1, mi_conexion, mi_recordset, False, False)
        
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "CveProceso"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "DesProceso"
    
    grid1.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        grid1.TextMatrix(i, 0) = Label1   'CveProceso
        grid1.TextMatrix(i, 1) = Label4  'DesProceso
        mi_recordset.MoveNext
        i = i + 1

    Wend
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub LlenaGrid2()

    'Se cargan los datos con los procesos.
    Dim i As Integer

    Set mi_recordset = New ADODB.Recordset
    
    'ist061009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT RP.CveProceso, P.DesProceso" & _
    '            " FROM TRutaProd AS RP, TProcesos AS P" & _
    '            " WHERE RP.CveProceso=P.CveProceso" & _
    '            " AND RP.CveRuta=" & Text1 & "" & _
    '            " ORDER BY RP.CveRuta, RP.CveProceso"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaRuta " & Text1, mi_conexion, mi_recordset, False, False)
        
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "CveProceso"
    Set Label6.DataSource = mi_recordset
    Label6.DataField = "DesProceso"
    
    Grid2.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label5   'CveProceso
        Grid2.TextMatrix(i, 1) = Label6  'DesProceso
        mi_recordset.MoveNext
        i = i + 1

    Wend
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    
    'ist061009 Call usersesion.Consulta(Consulta, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute Buscaruta2", mi_conexion, mi_recordset, Error, False)
    
    filasdisponibles = 1

    'Si hay registros
    If mi_recordset.RecordCount > 0 Then
        LimpiaControles
        Text1 = mi_recordset("CveRuta").value
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Entrar al procedimiento
        LlenaComboProcesos
        'Realiza la cabecera del grid
        grid1.Clear
        filasdisponibles = 2
        CabeceraGrid1
        'Llena los datos de grid
        CargaGrid1
        
        Grid2.Clear
        Grid2.Rows = 2
        CabeceraGrid2
        'Establecer la propiedad inicial a cada control
        InhabilitaControles
        TamañoControles
        BotonesInicial
    Else
        Text1 = ""
        mi_recordset.Close
        Set mi_recordset = Nothing
        'Realiza la cabecera del grid
        LlenaComboProcesos
        grid1.Clear
        filasdisponibles = 1
        CabeceraGrid1
        Grid2.Clear
        Grid2.Rows = 2
        CabeceraGrid2
        'Entrar al procedimiento
        LimpiaControles
        InhabilitaControles
        TamañoControles
        BotonesSinDatos
    End If
    
End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    
End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = True
    ComboProcesos.Locked = False
    ComboProcesos.Enabled = True
    grid1.Enabled = True
    Grid2.Enabled = True
    cmdAddProc.Enabled = True
    cmdDelProc.Enabled = True
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    Text1.Locked = False
    ComboProcesos.Locked = True
    grid1.Enabled = False
    Grid2.Enabled = False
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text1.MaxLength = 4
End Sub

Public Sub DesactivaBotones()
    'Establecer los botones a cada control
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = False
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesInicial()
    'Establecer los botones a cada control
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = True
    cmdInforme.Enabled = True
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
End Sub

Public Sub BotonesAgregar()
    'Establecer los botones a cada control
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
    
End Sub

Public Sub BotonesModificar()
    'Establecer los botones a cada control
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
    
End Sub

Public Sub BotonesSinDatos()
    'Establecer los botones a cada control
    cmdAddProc.Enabled = False
    cmdDelProc.Enabled = False
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = False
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
        'Consulta para traer el ultimo numero & _
         que esta dado de alta y sumar uno mas
        Set mi_recordset = New ADODB.Recordset
    
        'ist061009
        '        Query = "SELECT MAX(CveRuta)+1 AS MAXIMO" & _
        '        " FROM TRutaProd"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Buscaruta3", mi_conexion, mi_recordset, False, False)
        
        'Si no se a dado de alta ninguno entonces se & _
         comienza en 1

        If Not IsNull(mi_recordset("MAXIMO").value) Then
            Text1 = mi_recordset("MAXIMO").value
        Else
            Text1 = 1
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        HabilitaControles
        BotonesAgregar
        LlenaComboProcesos
        grid1.Enabled = True
        grid1.Clear
        filasdisponibles = 1
        CabeceraGrid1
        ComboProcesos.SetFocus
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Uniformes Altima") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()

    Dim registro As Integer, i As Integer
    
    If Text1.Text = "" Then
        MsgBox "Proporcione la Cve. de Tela", vbInformation + vbOKOnly, "Uniformes Altima"
    
    ElseIf grid1.Rows < 2 Then
        MsgBox "Proporcione al menos un proceso en la lista", vbInformation + vbOKOnly, "Uniformes Altima"
        grid1.SetFocus

        Exit Sub
    
    Else

        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta

            'ist061009
            '            ConsultaCriterio = "SELECT CveRuta" & _
            '                " FROM TRutaProd" & _
            '                " WHERE CveRuta=" & Text1.Text & ""
            '
            Error = False
            '            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            Call usersesion.Consulta("Execute Buscaruta4 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label9.DataSource = mi_recordset
            Label9.DataField = "CveRuta"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label9 = "" Then
            
                For i = 1 To grid1.Rows - 1

                    If grid1.TextMatrix(i, 1) <> "" Then
                        
                        'Datos a insertar
                        'ist061009
                        '                        Inserta = "INSERT INTO TRutaProd(CveRuta" & _
                        '                                ", CveProceso)" & _
                        '                                " VALUES(" & Text1.Text & "" & _
                        '                                "," & grid1.TextMatrix(i, 0) & ")"
                        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        'Comando que inserta la nueva Tela en la bd
                        'ist061009 Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                        Call usersesion.InsertarDatos("Execute AgregarRutaProd " & Text1.Text & "," & grid1.TextMatrix(i, 0), mi_conexion, mi_comando, registro, Error)
                        
                        If Error = True Then
                            
                        End If
                        
                    End If

                Next
                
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
            'si el botón Modificar esta editable
            'Entra al procedimiento
            LlenaGrid2

            Grid2.Rows = Grid2.Rows
            
            'Ciclo para actualizar
            For i = 1 To grid1.Rows - 1

                If Grid2.Rows > i Then
                    If grid1.TextMatrix(i, 1) <> "" Then
                        'Comando que actualiza un registro
                        'ist061009
                        '                        Actualiza = "UPDATE TRutaProd" & _
                        '                        " SET CveProceso=" & grid1.TextMatrix(i, 0) & "" & _
                        '                        " WHERE CveRuta =" & Text1.Text & "" & _
                        '                        " AND CveProceso=" & Grid2.TextMatrix(i, 0) & ""
                        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        'Comando que actualiza la Tela en la bd
                        'ist061009 Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                        Call usersesion.ActualizarDatos("Execute ActualizarRutaProd " & Text1.Text & "," & Grid2.TextMatrix(i, 0) & "," & grid1.TextMatrix(i, 0), mi_conexion, mi_comando, registro, Error)
                        
                    End If

                Else

                    If grid1.TextMatrix(i, 1) <> "" Then
                        'Comando que inserta un registro
                        
                        'Datos a insertar
                        'ist061009
                        '                        Inserta = "INSERT INTO TRutaProd(CveRuta" & _
                        '                                ", CveProceso)" & _
                        '                                " VALUES(" & Text1.Text & "" & _
                        '                                "," & grid1.TextMatrix(i, 0) & ")"
                        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        'Comando que inserta la nueva Tela en la bd
                        'ist061009 Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                        Call usersesion.InsertarDatos("Execute AgregarRutaProd " & Text1.Text & "," & grid1.TextMatrix(i, 0), mi_conexion, mi_comando, registro, Error)
                        
                    End If
                End If

            Next i
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                SeCambio = 0
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If
        End If
        
        'Hacer el armado General
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdModificar_Click()

    If Text1.Text <> "" Then

        'Si el boton de modificar no dice Cancelar
        If Left(cmdModificar.Caption, 10) = "&Modificar" Then
            'Se cambiar de nombre este botón y la imagen
            cmdModificar.Caption = "Cancelar"
            cmdModificar.Picture = Picture3.Picture
            cmdModificar.ToolTipText = "Cancelar"
            'Cambiar las propiedades de los controles
            BotonesModificar
            HabilitaControles
            LlenaComboProcesos
            'ComboProcesos.SetFocus
    
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Uniformes Altima") = vbYes Then
            'Se cambiar de nombre este botón y la imagen
            cmdModificar.Caption = "&Modificar"
            cmdModificar.Picture = Picture2.Picture
            cmdModificar.ToolTipText = "Modificar un Registro"
            LlenaComboProcesos
            
            'Hacer el armado General
            ArmadoGeneral
            
            SeCambio = 0
        
        End If

    Else
        MsgBox "No hay registros para modificar", vbCritical, "Uniformes Altima"
    End If

End Sub

Private Sub cmdBusquedaAvanzada_Click()

    Dim fBusqueda As BusquedaGral

    If SeCambio = 0 Then
    
        Set fBusqueda = New BusquedaGral
        'llama la pantalla del busqueda avanzada
        NameConecction = 0
        Query = "Select * FROM TRutaProd"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
        Else
            'Se vuelve a realizar la consulta
            'realizar la consulta para buscar el proceso
            Set mi_recordset = New ADODB.Recordset
    
            'IST061009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT Distinct(CveRuta) AS Ruta" & _
            '            " FROM TRutaProd" & _
            '            " WHERE CveRuta=" & NameConecction & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute mostrarRutaProd2 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.RecordCount > 0 Then
                Text1 = mi_recordset("Ruta").value
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                'Entrar al procedimiento
                LlenaComboProcesos
                'Realiza la cabecera del grid
                grid1.Clear
                filasdisponibles = 2
                CabeceraGrid1
                'Llena los datos de grid
                CargaGrid1
            
                Grid2.Clear
                Grid2.Rows = 2
                CabeceraGrid2
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                ComboProcesos.Enabled = True
                ComboProcesos.Locked = False
                grid1.Enabled = True
                Grid2.Enabled = True
                cmdAgregar.Enabled = False
                cmdModificar.Enabled = True
                cmdBusquedaAvanzada.Enabled = False
                cmdGuardar.Enabled = True
                cmdInforme.Enabled = False
                cmdAddProc.Enabled = True
                cmdDelProc.Enabled = True
                cmdCerrar.Enabled = True
                'Se cambia de nombre este botón y la imagen
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                'ComboProcesos.SetFocus
                'SeCambio = 0
            Else
                MsgBox "La ruta que busca no existe", vbCritical, "Uniformes Altima"
                mi_recordset.Close
                Set mi_recordset = Nothing
            End If
        End If

    ElseIf SeCambio = 1 Then
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If Text1 = "" Then
            MsgBox "Introduce un No. de Material para realizar la búsqueda.", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
        Else
    
            'Se vuelve a realizar la consulta
            'realizar la consulta para buscar el proceso
            Set mi_recordset = New ADODB.Recordset
    
            'ist061009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT Distinct(CveRuta) AS Ruta" & _
            '            " FROM TRutaProd" & _
            '            " WHERE CveRuta=" & Text1 & ""
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute mostrarRutaProd2 " & Text1, mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.RecordCount > 0 Then
                Text1 = mi_recordset("Ruta").value
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                'Entrar al procedimiento
                LlenaComboProcesos
                'Realiza la cabecera del grid
                grid1.Clear
                filasdisponibles = 2
                CabeceraGrid1
                'Llena los datos de grid
                CargaGrid1
            
                Grid2.Clear
                Grid2.Rows = 2
                CabeceraGrid2
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                ComboProcesos.Enabled = False
                ComboProcesos.Locked = False
                grid1.Enabled = False
                Grid2.Enabled = False
                cmdAgregar.Enabled = False
                cmdBusquedaAvanzada.Enabled = False
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = True
                cmdInforme.Enabled = False
                cmdAddProc.Enabled = True
                cmdDelProc.Enabled = True
                cmdCerrar.Enabled = True
                'Se cambia de nombre este botón y la imagen
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                'ComboProcesos.SetFocus
                'SeCambio = 0
            Else
                MsgBox "La ruta que busca no existe", vbCritical, "Uniformes Altima"
                Text1 = ClaveAnterior
                SeCambio = 0
                mi_recordset.Close
                Set mi_recordset = Nothing
            End If
        End If
    
    End If
    
End Sub

Private Sub cmdControles_Click(Index As Integer)
    
    If Text1 <> "" Then
        'De acuerdo al control que se este seleccionando
        'Entra al procedimiento
        MoverRegistro (Index)
        
        If mi_recordset.RecordCount > 0 Then
            Text1 = mi_recordset("Ruta").value
            mi_recordset.Close
            Set mi_recordset = Nothing

            'Entrar al procedimiento
            LlenaComboProcesos
            'Realiza la cabecera del grid
            grid1.Clear
            filasdisponibles = 2
            CabeceraGrid1
            'Llena los datos de grid
            CargaGrid1
            
            Grid2.Clear
            Grid2.Rows = 2
            CabeceraGrid2
            'Establecer la propiedad inicial a cada control
            InhabilitaControles
            TamañoControles
            BotonesInicial
        Else
            Text1 = ""
            mi_recordset.Close
            Set mi_recordset = Nothing
            'Realiza la cabecera del grid
            LlenaComboProcesos
            grid1.Clear
            filasdisponibles = 1
            CabeceraGrid1
            Grid2.Clear
            Grid2.Rows = 2
            CabeceraGrid2
            'Entrar al procedimiento
            LimpiaControles
            InhabilitaControles
            TamañoControles
            BotonesSinDatos
        End If
        
    End If

End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    
    'Se vuelve a realizar la consulta
    'realizar la consulta para buscar el proceso
    Error = False
    
    'ist061009
    '    ConsultaCriterio = "SELECT Distinct(CveRuta) AS Ruta" & _
    '            " FROM TRutaProd ORDER BY CveRuta"
    '    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    Call usersesion.Consulta("Execute mostrarRutaProd3", mi_conexion, mi_recordset, Error, False)
    
    'Busca el registro del text1
    'mi_recordset.Find "CveRuta=" & Trim(Text1.Text) & ""
    mi_recordset.Find "Ruta=" & Text1.Text & ""
    
    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    'De acuerdo al botón
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

Sub LlenaComboProcesos()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist061009
    '    With mi_recordset   'Abrir un Recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT DesProceso" & _
    '        " FROM TProcesos" & _
    '        " ORDER BY CveProceso;"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaProceso3", mi_conexion, mi_recordset, False, False)
    
    ComboProcesos.Clear

    While Not mi_recordset.EOF

        ComboProcesos.AddItem mi_recordset("DesProceso").value
        mi_recordset.MoveNext

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub cmdAddProc_Click()

    Dim i As Integer

    If ComboProcesos <> "" Then

        For i = 1 To grid1.Rows - 1

            If grid1.TextMatrix(i, 1) = ComboProcesos Then
                MsgBox "El proceso que desea agregar ya se encuentra en la lista.", vbInformation, "Uniformes Altima"

                Exit Sub

            End If

        Next

        With grid1
            .AddItem ""
            .TextMatrix(.Rows - 1, 1) = ComboProcesos
        End With

        If grid1.Rows > 1 Then

            For i = 1 To grid1.Rows - 1

                Set mi_recordset = New ADODB.Recordset

                'ist061009
                '                With mi_recordset
                '                    .ActiveConnection = mi_conexion
                '                    .CursorLocation = adUseClient
                '                    .CursorType = adOpenStatic
                '                    .LockType = adLockOptimistic
                '                    .Source = "SELECT CveProceso" & _
                '                    " FROM TProcesos" & _
                '                    " WHERE DesProceso='" & grid1.TextMatrix(i, 1) & "'"
                '                    .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute BuscaProceso2 '" & grid1.TextMatrix(i, 1) & "'", mi_conexion, mi_recordset, False, False)

                Set Label7.DataSource = mi_recordset
                Label7.DataField = "CveProceso"

                grid1.TextMatrix(i, 0) = Label7

                mi_recordset.Close
                Set mi_recordset = Nothing
            
            Next

        End If

        ComboProcesos.SetFocus
    Else
        Beep
        MsgBox "Si quieres agregar un proceso a la lista de procesos," & vbCrLf & "debes seleccionar algun dato del combo procesos", vbCritical, "Uniformes Altima"
    End If

End Sub

Private Sub cmdDelProc_Click()

    'Si está seleccionada la última fila, no borrarla
    Dim c As Integer, r As Integer
    
    If FilaActual = 0 Then
        Beep
        MsgBox "Selecciona la fila que deseas quitar.", vbExclamation, "Uniformes Altima"

        Exit Sub

    End If
    
    If grid1.Rows = 2 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado", vbExclamation, "Uniformes Altima"
        
        For r = 1 To grid1.Rows - 1

            'Ciclo que sirve para pintar el grid del mismo color
            For c = 1 To grid1.Cols - 1
                grid1.ROW = r: grid1.col = c: grid1.ColSel = grid1.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HA38D61
                grid1.FillStyle = flexFillRepeat: grid1.CellBackColor = &H80000000: grid1.CellForeColor = &H80000012: grid1.FillStyle = flexFillSingle
            Next c

            'se vuelve a poner la fila en cero sin seleccionar
            FilaActual = 0
            ComboProcesos.SetFocus
        Next r

        Exit Sub

    End If
    
    If FilaActual <> 0 Then
        
        If MsgBox("¿Esta seguro que desea quitar el proceso de la lista.?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
            Set mi_recordset = New ADODB.Recordset
            
            'ist061009
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = "SELECT CveProceso" & _
            '                " FROM TRutaProd" & _
            '                " WHERE CveRuta=" & Text1.Text & "" & _
            '                " AND CveProceso=" & grid1.TextMatrix(FilaActual, 0) & ""
            '                .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Buscaruta5 " & Text1.Text & "," & grid1.TextMatrix(FilaActual, 0), mi_conexion, mi_recordset, False, False)
            
            Set Label8.DataSource = mi_recordset
            Label8.DataField = "CveProceso"
                  
            If Label8 <> "" Then
            
                'Elimina la fila seleccionada
                On Error Resume Next

                'ist06109
                '                Query = "DELETE FROM TRutaProd" & _
                '                " WHERE CveRuta = " & Text1 & "" & _
                '                " AND CveProceso= " & grid1.TextMatrix(FilaActual, 0) & ""
                
                XSQL = "Execute EliminarRutaProd " & Text1 & "," & grid1.TextMatrix(FilaActual, 0)
                'ist061009 mi_conexion.Execute Query, , adCmdText
                '                mi_conexion.Execute XSQL, , adCmdText
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                
                grid1.RemoveItem FilaActual
            Else
                grid1.RemoveItem FilaActual
            End If
            
            For r = 1 To grid1.Rows - 1

                'Ciclo que sirve para pintar el grid del mismo color
                For c = 1 To grid1.Cols - 1
                    grid1.ROW = r: grid1.col = c: grid1.ColSel = grid1.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HA38D61
                    grid1.FillStyle = flexFillRepeat: grid1.CellBackColor = &H8000000: grid1.CellForeColor = &H80000012: grid1.FillStyle = flexFillSingle
                Next c

                'se vuelve a poner la fila en cero sin seleccionar
                FilaActual = 0
                ComboProcesos.SetFocus
            Next r

        End If
    End If

End Sub

Private Sub grid1_Click()

    Dim c As Integer, r As Integer

    FilaActual = grid1.RowSel
        
    'Ciclo que sirve para pintar la fila seleccionada & _
     de un color y las otras del mismo

    For r = 1 To grid1.Rows - 1

        If FilaActual = r Then

            For c = 1 To grid1.Cols - 1
                grid1.ROW = r: grid1.col = c: grid1.ColSel = grid1.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HA38D61
                grid1.FillStyle = flexFillRepeat: grid1.CellBackColor = &H40C0&: grid1.CellForeColor = &H8000000E: grid1.FillStyle = flexFillSingle
            Next c

        Else

            For c = 1 To grid1.Cols - 1
                grid1.ROW = r: grid1.col = c: grid1.ColSel = grid1.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HC2E0ED &H6A6A6A
                grid1.FillStyle = flexFillRepeat: grid1.CellBackColor = &H80000000: grid1.CellForeColor = &H80000012: grid1.FillStyle = flexFillSingle
            Next c

        End If

    Next r
    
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
            .DoCmd.OpenReport "IRutasProd", acViewPreview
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
