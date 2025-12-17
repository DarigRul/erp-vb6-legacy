VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_TELAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Catalago de Telas"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmtelas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmtelas.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text13 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3960
      TabIndex        =   45
      Top             =   4020
      Width           =   1455
   End
   Begin VB.ComboBox cboComposicion 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   1560
      TabIndex        =   43
      Top             =   4020
      Width           =   1335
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
      MouseIcon       =   "frmtelas.frx":F185
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":F48F
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   5760
      Width           =   855
   End
   Begin VB.TextBox Text12 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3960
      TabIndex        =   40
      Top             =   3480
      Width           =   1455
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   720
      Picture         =   "frmtelas.frx":F799
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   22
      Top             =   5880
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   5280
      MouseIcon       =   "frmtelas.frx":FC33
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":FF3D
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   4560
      MouseIcon       =   "frmtelas.frx":1037F
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":10689
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   3120
      MouseIcon       =   "frmtelas.frx":10ACB
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":10DD5
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3840
      MouseIcon       =   "frmtelas.frx":11217
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":11521
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   6720
      Width           =   615
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   6480
      MouseIcon       =   "frmtelas.frx":11963
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":11C6D
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   5760
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   2880
      MouseIcon       =   "frmtelas.frx":12102
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":1240C
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Modificar un Registro"
      Top             =   5760
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmtelas.frx":12862
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":12B6C
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Agregar un Registro"
      Top             =   5760
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   1680
      MouseIcon       =   "frmtelas.frx":13006
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":13310
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Guardar un Registro"
      Top             =   5760
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   5280
      MouseIcon       =   "frmtelas.frx":137D7
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":13AE1
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5760
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   7680
      MouseIcon       =   "frmtelas.frx":13F4D
      MousePointer    =   99  'Custom
      Picture         =   "frmtelas.frx":14257
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Salir de la Ventana"
      Top             =   5760
      Width           =   855
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      TabIndex        =   11
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Top             =   2040
      Width           =   3855
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   10
      Top             =   3000
      Width           =   1455
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3120
      TabIndex        =   9
      Top             =   3000
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6840
      TabIndex        =   8
      Top             =   2040
      Width           =   1935
   End
   Begin VB.TextBox Text6 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6840
      TabIndex        =   7
      Top             =   2520
      Width           =   1935
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6840
      TabIndex        =   6
      Top             =   3000
      Width           =   1935
   End
   Begin VB.TextBox Text8 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6840
      TabIndex        =   5
      Top             =   3480
      Width           =   1935
   End
   Begin VB.ComboBox cboForro 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   1560
      TabIndex        =   4
      Top             =   3480
      Width           =   1335
   End
   Begin VB.TextBox Text10 
      BackColor       =   &H00E0D3C5&
      Height          =   975
      Left            =   1560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   4560
      Width           =   7215
   End
   Begin VB.TextBox Text11 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   2520
      Width           =   3855
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   7200
      TabIndex        =   3
      Top             =   1560
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   -2147483648
      CalendarTitleBackColor=   -2147483627
      CalendarTitleForeColor=   -2147483648
      CalendarTrailingForeColor=   -2147483633
      Format          =   183566337
      CurrentDate     =   38503
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmtelas.frx":14561
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   25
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
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   3000
      Picture         =   "frmtelas.frx":14795
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   24
      Top             =   5880
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   1800
      Picture         =   "frmtelas.frx":14BEB
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   23
      Top             =   5880
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Cierre:"
      Height          =   195
      Left            =   3000
      TabIndex        =   46
      Top             =   4020
      Width           =   900
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Composición:"
      Height          =   195
      Left            =   480
      TabIndex        =   44
      Top             =   4020
      Width           =   945
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Hilo"
      Height          =   255
      Left            =   3000
      TabIndex        =   41
      Top             =   3480
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      Height          =   255
      Left            =   480
      TabIndex        =   39
      Top             =   1560
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   480
      TabIndex        =   38
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Línea:"
      Height          =   255
      Left            =   480
      TabIndex        =   37
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Forro:"
      Height          =   255
      Left            =   480
      TabIndex        =   36
      Top             =   3480
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Composición:"
      Height          =   255
      Left            =   5520
      TabIndex        =   35
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho:"
      Height          =   255
      Left            =   5520
      TabIndex        =   34
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Costo Promedio:"
      Height          =   255
      Left            =   5520
      TabIndex        =   33
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Existencia:"
      Height          =   255
      Left            =   5520
      TabIndex        =   32
      Top             =   3480
      Width           =   975
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Alta:"
      Height          =   255
      Left            =   6000
      TabIndex        =   31
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Label11"
      Height          =   255
      Left            =   4080
      TabIndex        =   30
      Top             =   3000
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Label12"
      Height          =   255
      Left            =   4560
      TabIndex        =   29
      Top             =   3000
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   2880
      TabIndex        =   28
      Top             =   1560
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Indicaciones:"
      Height          =   255
      Left            =   480
      TabIndex        =   27
      Top             =   4560
      Width           =   975
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Color:"
      Height          =   255
      Left            =   480
      TabIndex        =   26
      Top             =   2520
      Width           =   975
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   360
      Picture         =   "frmtelas.frx":14EF5
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_TELAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE TELAS ********************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar una tela
'             de la Base de datos en la tabla TTelas.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim Query              As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Dim mi_parametro       As ADODB.Parameter

Private NameConecction As String

Dim MAXIMO             As Integer

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim ClaveAnterior      As String, SeCambio As Integer

Dim vFamComposicionId  As Integer

Private Sub cboComposicion_Click()
    vFamComposicionId = cboComposicion.ItemData(cboComposicion.ListIndex) 'Familia Composicion
End Sub

Private Sub cboComposicion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CboForro_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta393 '" & cboForro.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "DesForr"
    cboForro.ToolTipText = Trim(Label11)
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cboForro_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboForro_Validate(Cancel As Boolean)
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta395 '" & cboForro.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "DesForr"
    cboForro.ToolTipText = Trim(Label11)
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Text1_Click()

    If Text1 <> "" Then
        ClaveAnterior = Text1.Text
        SeCambio = 1
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    
    '    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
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
    
    '    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    
    '    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    
    '    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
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

Private Sub Text8_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)
    '    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Ajusta Me
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    vFamComposicionId = 0 'Familia Composicion
    LlenaCboForro
    LlenaCboComposiciones
    ArmadoGeneral
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Reajusta Me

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
  
    Set CATALOGO_DE_TELAS = Nothing  'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Sub LlenaCboForro()

    With cboForro
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta392", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.cboForro.AddItem mi_recordset("CveForr").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub LlenaCboComposiciones()

    With cboComposicion 'Familia Composicion
        .Clear
        vFamComposicionId = 0
        
        xQuery = "Execute ComboFamComposicionTelas"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        '.AddItem "Sin Definir"
        '.ItemData(.NewIndex) = 0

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

Public Sub ArmadoGeneral()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    
    'Consulta para saber si ya existen Telas en la bd
    
    Call usersesion.Consulta("Execute Consulta769", mi_conexion, mi_recordset, Error, False)
     
    If mi_recordset.RecordCount > 0 Then
        
        InhabilitaControles
        TamañoControles
        BotonesInicial
        LimpiaControles
        llenadatos
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        LimpiaControles
        InhabilitaControles
        TamañoControles
        BotonesSinDatos
        
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Armado General"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Public Sub InhabilitaControles()
    Text1.Locked = False
    Text2.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text5.Locked = True
    Text6.Locked = True
    Text7.Locked = True
    Text8.Locked = True
    Text10.Locked = True
    Text11.Locked = True
    Text12.Locked = True
    Text13.Locked = True
    dt1.Enabled = False
    cboForro.Locked = True
    cboComposicion.Locked = True
End Sub

Public Sub TamañoControles()
    Text1.MaxLength = 7
    Text2.MaxLength = 40
    Text3.MaxLength = 5
    Text5.MaxLength = 100
    Text6.MaxLength = 5
    Text7.MaxLength = 8
    Text8.MaxLength = 8
    Text11.MaxLength = 20
    Text12.MaxLength = 15
    Text13.MaxLength = 15
End Sub

Public Sub BotonesInicial()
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

Public Sub LimpiaControles()
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = ""
    Text8 = ""
    Text10 = ""
    Text11 = ""
    Text12 = ""
    Text13 = ""
    dt1.value = Date
    cboForro = ""
    cboComposicion.Text = ""
End Sub

Public Sub llenadatos()
    Text1 = mi_recordset("CveTela").value
    Text2 = mi_recordset("DesTela").value
    Text3 = mi_recordset("Lintela").value
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "DesForr"
    Text5 = mi_recordset("Composi").value
    Text6 = mi_recordset("Ancho").value
    Text7 = mi_recordset("CosProm").value
    Text8 = mi_recordset("Existen").value
    Text10 = mi_recordset("Indicaciones").value
    Text12 = mi_recordset("CveHilo").value
    Text13 = mi_recordset("CveCierre").value
    dt1 = mi_recordset("Fe_Alta").value
    Label12 = Trim(Label12)
    cboForro.ToolTipText = Label12
    cboForro.Text = mi_recordset("CveForr").value
    Text11 = mi_recordset("ColorVentas").value
    
    cboComposicion.Text = mi_recordset.Fields("DescripcionComposicion")
    vFamComposicionId = mi_recordset.Fields("FamComposicionId")
End Sub

Public Sub BotonesSinDatos()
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
      
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        HabilitaControles
        LimpiaControles
        Text1.SetFocus
        BotonesAgregar
        LlenaCboForro
        LlenaCboComposiciones
        
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        ArmadoGeneral
        
    End If

End Sub

Public Sub HabilitaControles()
    Text1.Locked = False
    Text2.Locked = False
    Text3.Locked = False
    Text4.Locked = False
    Text5.Locked = False
    Text6.Locked = False
    Text7.Locked = False
    Text8.Locked = False
    Text10.Locked = False
    Text11.Locked = False
    Text12.Locked = False
    Text13.Locked = False
    dt1.Enabled = True
    cboForro.Locked = False
    cboComposicion.Locked = False
End Sub

Public Sub BotonesAgregar()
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

Private Sub cmdModificar_Click()

    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        BotonesModificar
        HabilitaControles
        Text2.SelLength = Len(Text2.Text)
        Text2.SetFocus
    
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un Registro"
        
        ArmadoGeneral
        SeCambio = 0
        Text2.SetFocus
    End If

End Sub

Public Sub BotonesModificar()
    Text1.Locked = True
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

Public Sub DesactivaBotones()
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

Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        Elimina = "Execute Eliminar38 '" & Text1 & "'"
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
        
            MsgBox "El registro se ha eliminado", vbInformation, "Uniformes Altima"
        
        End If
        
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
            .DoCmd.OpenReport "ITelas", acViewPreview
            .DoCmd.Maximize
            .Application.Visible = True
        End With
        
        Set objAccess = Nothing

    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Private Sub cmdBusquedaAvanzada_Click()

    Dim fBusqueda As BusquedaGral

    If SeCambio = 0 Then
    
        Set fBusqueda = New BusquedaGral
        NameConecction = 0
        Query = "Select * FROM TTelas"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        If NameConecction = "0" Or NameConecction = "" Then
        
            If ClaveAnterior <> "" Then
                Text1 = ClaveAnterior
            End If
        
        Else
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta396 '" & NameConecction & "'", mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.BOF Then
                MsgBox "La tela que busca no existe", vbCritical, "Uniformes Altima"
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        End If
    
    ElseIf SeCambio = 1 Then
    
        If Text1 = "" Then
            MsgBox "Introduce una Clave de Tela para realizar la búsqueda.", vbCritical, "Uniformes Altima"
        Else
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta397 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.BOF Then
                MsgBox "La tela que busca no existe", vbCritical, "Uniformes Altima"
                Text1 = ClaveAnterior
                SeCambio = 0
                Text2.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        End If

    End If
    
End Sub

Private Sub cmdGuardar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce una clave de tela", vbInformation + vbOKOnly
        Text1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione la descripcion de la tela", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text11.Text = "" Then
        MsgBox "Proporcione el color de la tela", vbInformation + vbOKOnly
        Text11.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text3.Text = "" Then
        MsgBox "Proporcione la línea de la tela", vbInformation + vbOKOnly
        Text3.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf Text5.Text = "" Then
        MsgBox "Proporcione la composición de la tela", vbInformation + vbOKOnly
        Text5.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf dt1 = "" Then
        MsgBox "Proporcione la fecha de alta", vbInformation + vbOKOnly
        dt1.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf cboForro.Text = "" Then
        MsgBox "Seleccione un forro para la tela", vbInformation + vbOKOnly
        cboForro.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf (Len(Trim(cboComposicion.Text)) <= 0) Or (LCase(Trim(cboComposicion.Text)) = "sin definir") Then
        MsgBox "Seleccione una composición para la tela", vbInformation + vbOKOnly
        cboComposicion.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else

        If Text6.Text = "" Then
            Text6.Text = "0"
        End If
        
        If Text7.Text = "" Then
            Text7.Text = 0
        End If
        
        If Text8.Text = "" Then
            Text8.Text = 0
        End If
        
        If Text10.Text = "" Then
            Text10.Text = "."
        End If
        
        If Text12.Text = "" Then
            Text12.Text = "."
        End If
        
        If Text13.Text = "" Then
            Text13.Text = "."
        End If
        
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            Error = False
            Call usersesion.Consulta("Execute Consulta391 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
            
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "CveTela"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label13 = "" Then
                
                Inserta = "Execute Agregar65 "
                Inserta = Inserta & "'" & Text1.Text & "',"
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Text3.Text & "',"
                Inserta = Inserta & "'" & cboForro.Text & "',"
                Inserta = Inserta & "'" & Text5.Text & "',"
                Inserta = Inserta & "" & Text6.Text & ","
                Inserta = Inserta & "" & Text7.Text & ","
                Inserta = Inserta & "" & Text8.Text & ","
                Inserta = Inserta & "'" & Format(dt1.value, "yyyymmdd") & "',"
                Inserta = Inserta & "'" & Text10.Text & "',"
                Inserta = Inserta & "'" & Text11.Text & "',"
                Inserta = Inserta & "'" & Text12.Text & "',"
                Inserta = Inserta & "'" & Text13.Text & "',"
                Inserta = Inserta & "" & vFamComposicionId & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                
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
            Actualiza = "Execute Actualizar65 "
            Actualiza = Actualiza & "'" & Text1 & "',"
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Text3.Text & "',"
            Actualiza = Actualiza & "'" & cboForro.Text & "',"
            Actualiza = Actualiza & "'" & Text5.Text & "',"
            Actualiza = Actualiza & "" & Text6.Text & ","
            Actualiza = Actualiza & "" & Text7.Text & ","
            Actualiza = Actualiza & "" & Text8.Text & ","
            Actualiza = Actualiza & "'" & Format(dt1.value, "yyyymmdd") & "',"
            Actualiza = Actualiza & "'" & Text10.Text & "',"
            Actualiza = Actualiza & "'" & Text11.Text & "',"
            Actualiza = Actualiza & "'" & Text12.Text & "',"
            Actualiza = Actualiza & "'" & Text13.Text & "',"
            Actualiza = Actualiza & "" & vFamComposicionId & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
                SeCambio = 0
            End If
        End If
        
    End If
    
    ArmadoGeneral
            
End Sub

Private Sub cmdControles_Click(Index As Integer)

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
    Error = False
    Call usersesion.Consulta("Execute Consulta394", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "CveTela='" & Trim(Text1.Text) & "'"

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub
