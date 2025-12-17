VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_PRECIOSPORRANGO 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   3435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7350
   Icon            =   "catalogo_preciosPorRango.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3435
   ScaleWidth      =   7350
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text10 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2640
      MaxLength       =   6
      TabIndex        =   1
      Top             =   1500
      Width           =   2055
   End
   Begin VB.PictureBox Picture4 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   5280
      Picture         =   "catalogo_preciosPorRango.frx":030A
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   14
      Top             =   420
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture5 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   4320
      Picture         =   "catalogo_preciosPorRango.frx":0614
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   13
      Top             =   420
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   5160
      MouseIcon       =   "catalogo_preciosPorRango.frx":0B57
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_preciosPorRango.frx":0E61
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Modificar un Registro"
      Top             =   300
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   4080
      MouseIcon       =   "catalogo_preciosPorRango.frx":12B6
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_preciosPorRango.frx":15C0
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Buscar un Registro"
      Top             =   300
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2640
      MaxLength       =   6
      TabIndex        =   0
      Top             =   1080
      Width           =   2055
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   5640
      MousePointer    =   3  'I-Beam
      TabIndex        =   9
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text8 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   5640
      MousePointer    =   3  'I-Beam
      TabIndex        =   5
      Text            =   "0"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text7 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   4320
      MousePointer    =   3  'I-Beam
      TabIndex        =   8
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   4320
      MousePointer    =   3  'I-Beam
      TabIndex        =   4
      Text            =   "0"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   1560
      MousePointer    =   3  'I-Beam
      TabIndex        =   2
      Text            =   "0"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   1560
      MousePointer    =   3  'I-Beam
      TabIndex        =   6
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   2880
      MousePointer    =   3  'I-Beam
      TabIndex        =   3
      Text            =   "0"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text5 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   2880
      MousePointer    =   3  'I-Beam
      TabIndex        =   7
      Text            =   "0"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6240
      MouseIcon       =   "catalogo_preciosPorRango.frx":1B03
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_preciosPorRango.frx":1E0D
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salir de la Ventana"
      Top             =   300
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "catalogo_preciosPorRango.frx":2117
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   15
      Top             =   3165
      Width           =   7350
      _ExtentX        =   12965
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
            Object.Width           =   7303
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
   Begin VB.Label lblNoPrenda 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Prenda final:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   25
      Top             =   1500
      Width           =   2235
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Prenda inicial:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   24
      Top             =   1080
      Width           =   2235
   End
   Begin VB.Label Label48 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Precios Nuevos"
      Height          =   255
      Left            =   4320
      TabIndex        =   23
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label Label47 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Local"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4560
      TabIndex        =   22
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Foráneo"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5880
      TabIndex        =   21
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label Label36 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Foráneo"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3240
      TabIndex        =   20
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label Label35 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Local"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1920
      TabIndex        =   19
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label Label34 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Precios Anteriores"
      Height          =   255
      Left            =   1560
      TabIndex        =   18
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Poliester:"
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Otra Composición:"
      Height          =   255
      Left            =   240
      TabIndex        =   16
      Top             =   2640
      Width           =   1335
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   240
      Picture         =   "catalogo_preciosPorRango.frx":234B
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2385
   End
End
Attribute VB_Name = "CATALOGO_PRECIOSPORRANGO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE PRECIOS X RANGO DE MODELOS ******************************'
'********************************************************************************'
'Descripción: Programa para modificar los precios por un rango de modelos en la tabla de TPrendas
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const CB_FINDSTRING = &H14C

Private Const CB_ERR = (-1)

Private m_bEditFromCode As Boolean

Dim mi_comando          As Command

Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim Query               As String

Dim registro            As Integer

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    Ajusta Me
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Catálogo de Precios X Rango de Modelo"
    
    'Establecer la Propiedad Inicial a cada Control
    Text1.Text = ""
    Text10.Text = ""
    Text2.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Text6.Enabled = False
    Text7.Enabled = False
    Text8.Enabled = False
    Text9.Enabled = False
    Text1.MaxLength = 6
    Text10.MaxLength = 6
    Text2.MaxLength = 5
    Text3.MaxLength = 5
    Text4.MaxLength = 5
    Text5.MaxLength = 5
    Text6.MaxLength = 5
    Text7.MaxLength = 5
    Text8.MaxLength = 5
    Text9.MaxLength = 5
    cmdModificar.Enabled = False
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_PRECIOSPORRANGO = Nothing
End Sub

Private Sub cmdBuscar_Click()

    If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
        If Len(Trim(Text1.Text)) <= 0 Then
            MsgBox "No ha especificado el rango inicial", Box_Exclamacion
            Text1.SetFocus

            Exit Sub

        End If

        If Len(Trim(Text10.Text)) <= 0 Then
            MsgBox "No ha especificado el rango final", Box_Exclamacion
            Text10.SetFocus

            Exit Sub

        End If

        'Consulta para buscar datos de la prenda especifica
        Set mi_recordset = New ADODB.Recordset
    
        Call usersesion.Consulta("Execute BuscarPreciosPrendas '" & Text1 & "','" & Text10 & "'", mi_conexion, mi_recordset, False, False)
            
        'Si el registro no existe
        If mi_recordset.BOF Then
            MsgBox "El rango que busca no existe", vbCritical, "Error al buscar el rango de Prendas"
            Text1.SetFocus
        Else
            'Si el registro existe
            'Se cambiar de nombre este botón y la imagen
            cmdBuscar.Caption = "Cancelar"
            cmdBuscar.Picture = Picture4.Picture
            cmdBuscar.ToolTipText = "Cancelar"
            'Cambiar las propiedades de los controles
            Text1.Enabled = False
            Text10.Enabled = False
            Text2.Enabled = True
            Text3.Enabled = True
            Text4.Enabled = True
            Text5.Enabled = True
            Text6.Enabled = True
            Text7.Enabled = True
            Text8.Enabled = True
            Text9.Enabled = True
            cmdModificar.Enabled = True
            cmdCerrar.Enabled = False
            
            'Llena los datos de la consulta en cada control
            'On Error Resume Next
            Text2 = mi_recordset("PolLoc").value
            Text3 = mi_recordset("OtraLoc").value
            Text4 = mi_recordset("PolFor").value
            Text5 = mi_recordset("OtraFor").value
            Text6 = mi_recordset("PolLocN").value
            Text7 = mi_recordset("OtraLocN").value
            Text8 = mi_recordset("PolForN").value
            Text9 = mi_recordset("OtraForN").value
                    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            Text6.SetFocus
        
        End If
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdBuscar.Caption = "&Buscar"
        cmdBuscar.Picture = Picture5.Picture
        cmdBuscar.ToolTipText = "Buscar un rango de prendas"
        Text1.Text = ""
        Text10.Text = ""
        Text2.Text = 0
        Text3.Text = 0
        Text4.Text = 0
        Text5.Text = 0
        Text6.Text = 0
        Text7.Text = 0
        Text8.Text = 0
        Text9.Text = 0
        Text1.Enabled = True
        Text10.Enabled = True
        Text2.Enabled = False
        Text3.Enabled = False
        Text4.Enabled = False
        Text5.Enabled = False
        Text6.Enabled = False
        Text7.Enabled = False
        Text8.Enabled = False
        Text9.Enabled = False
        cmdModificar.Enabled = False
        cmdCerrar.Enabled = True
        Text1.SetFocus
    End If

End Sub

Private Sub cmdModificar_Click()
    
    If MsgBox("¿Esta seguro que desea cambiar el precio del rango?", vbYesNo + vbExclamation, "Uniformes Altima") = vbYes Then
        If Text2.Text = "" Then
            Text2.Text = 0
        End If
        
        If Text3.Text = "" Then
            Text3.Text = 0
        End If
        
        If Text4.Text = "" Then
            Text4.Text = 0
        End If
        
        If Text5.Text = "" Then
            Text5.Text = 0
        End If
        
        If Text6.Text = "" Then
            Text6.Text = 0
        End If
        
        If Text7.Text = "" Then
            Text7.Text = 0
        End If
        
        If Text8.Text = "" Then
            Text8.Text = 0
        End If
        
        If Text9.Text = "" Then
            Text9.Text = 0
        End If
    
        'Comando para actualizar un registro
        Set mi_comando = New ADODB.Command
        'On Error Resume Next
        
        Query = "Execute ActualizarPreciosPrendas "
        Query = Query & "'" & Text1.Text & "',"
        Query = Query & "'" & Text10.Text & "',"
        Query = Query & "" & Text2.Text & ","
        Query = Query & "" & Text3.Text & ","
        Query = Query & "" & Text4.Text & ","
        Query = Query & "" & Text5.Text & ","
        Query = Query & "" & Text6.Text & ","
        Query = Query & "" & Text7.Text & ","
        Query = Query & "" & Text8.Text & ","
        Query = Query & "" & Text9.Text & ""
        
        registro = 0
        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

        If registro > 0 Then
            MsgBox "El rango ha sido modificado", vbInformation + vbOKOnly
            'Cambia las propiedades de cada control
            Text1.Text = ""
            Text10.Text = ""
            Text2.Text = 0
            Text3.Text = 0
            Text4.Text = 0
            Text5.Text = 0
            Text6.Text = 0
            Text7.Text = 0
            Text8.Text = 0
            Text9.Text = 0
            Text1.Enabled = True
            Text10.Enabled = True
            Text2.Enabled = False
            Text3.Enabled = False
            Text4.Enabled = False
            Text5.Enabled = False
            Text6.Enabled = False
            Text7.Enabled = False
            Text8.Enabled = False
            Text9.Enabled = False
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture5.Picture
            cmdBuscar.ToolTipText = "Buscar un rango de prendas"
            cmdModificar.Enabled = True
            cmdCerrar.Enabled = True
            Text1.SetFocus
        End If
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    
    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub
