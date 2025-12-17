VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirClientesxAgente 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3000
   ClientLeft      =   45
   ClientTop       =   435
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   5220
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExportarExcel 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Exportar"
      Height          =   735
      Left            =   480
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirClientesxAgente.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2040
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   3660
      MouseIcon       =   "frmImprimirClientesxAgente.frx":0CCA
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirClientesxAgente.frx":0FD4
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2040
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   2160
      MouseIcon       =   "frmImprimirClientesxAgente.frx":1C9E
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirClientesxAgente.frx":1FA8
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2040
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   698
      TabIndex        =   1
      Top             =   780
      Width           =   3825
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   0
         ItemData        =   "frmImprimirClientesxAgente.frx":2C72
         Left            =   900
         List            =   "frmImprimirClientesxAgente.frx":2C74
         TabIndex        =   4
         Top             =   360
         Width           =   2760
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Left            =   180
         OleObjectBlob   =   "frmImprimirClientesxAgente.frx":2C76
         TabIndex        =   5
         Top             =   420
         Width           =   615
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   120
      Top             =   1470
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5220
      DesignHeight    =   3000
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "frmImprimirClientesxAgente.frx":2CE0
      Top             =   960
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Catálogo de Clientes Por Agente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   5055
   End
End
Attribute VB_Name = "frmImprimirClientesxAgente"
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

Dim vAgenteId    As Integer

Private Sub cmdExportarExcel_Click()

    Dim vsparametros As String

    Dim xlsApp       As Object

    Dim xlsWkBook    As Object

    Dim xlsWkHoja    As Object

    Dim iFila        As Integer, IColumna As Integer

    Dim ren, col As Integer
  
    vsparametros = vAgenteId
    
    '        Query = "Execute ComboAgentes "
    '            Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
    '        vNombreAgente = mi_recordset.Fields(vsParametros, "Descripcion").value
    '        mi_recordset.Close
    '        Set mi_recordset = Nothing

    '        Combo1(index).ItemData (Combo1(index).ListIndex)
    '        Combo1.ItemData (Combo1.ListIndex)
    '        vNombreAgente = Combo1(index).ItemData(Combo1.selectedIndex).Text
    '        vNombreAgente = Combo1.Item.Text
        
    'If vsParametros <> 0 Then
    
    Query = "Execute RptExportarClientesPorAgente " & vsparametros
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
            
    'Creamos el objeto de instancia de Excel y sus propiedades
        
    Set xlsApp = CreateObject("Excel.Application")
    Set xlsWkBook = xlsApp.Workbooks.Add
    Set xlsWkHoja = xlsWkBook.Worksheets(1)
                
    'Aparece la pantalla de proceso
        
    '        FProceso.Visible = True
    '        Set_Barra
    '        LbProceso.Caption = " Espere mientras se hace un respaldo de los datos en un documento de Excel."
    '        LbCaso.Caption = "Exportando..."
            
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    '    For iFila = 1 To mi_recordset.GetRows
    iFila = 0

    Do While Not mi_recordset.EOF
    
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado
        '            If iFila < mi_recordset.Rows Then
        '                DibujaBarra (iFila / mi_recordset.Fields.count)
        '            End If
    
        For IColumna = 0 To mi_recordset.Fields.count - 1
            xlsWkHoja.Cells(iFila + 1, IColumna + 1) = mi_recordset.Fields(IColumna).value 'Agregamos el dato del grid a la celda de excel
            
        Next IColumna

        iFila = iFila + 1
        mi_recordset.MoveNext
        
    Loop

    '    Next iFila
    
    '    'Método Largo
    '
    '    'Insertando los registros de "FechaCotización" en la Hoja de Excel
    '    col = 1
    '    ren = 2
    '    While Not mi_recordset.EOF
    '        xlsWkHoja.Cells(ren, col).value = mi_recordset.Fields("FechaCotizacion")
    '        ren = ren + 1
    '        mi_recordset.MoveNext
    '    Wend
         
    'Automatiza el ancho y largo de las celdas
    xlsApp.Selection.CurrentRegion.Columns.AutoFit
    xlsApp.Selection.CurrentRegion.Rows.AutoFit
        
    'Esta intruccion nos sirve para agregar columnas o filas _
     en nuestra hoja de excel
    'xlsWkHoja.Columns(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
        
    'Agregamos el Nombre de las Columnas en nuestra Hoja de Excel
    iFila = 2

    For IColumna = 0 To mi_recordset.Fields.count - 1
        xlsWkHoja.Cells(iFila + 1, IColumna + 1) = mi_recordset.Fields(IColumna).Name 'Agregamos el dato del grid a la celda de excel
        xlsWkHoja.Cells(iFila + 1, IColumna + 1).HorizontalAlignment = 3 'Centrar la celda horizontalmente
        xlsWkHoja.Cells(iFila + 1, IColumna + 1).VerticalAlignment = 2 'Centrar la celda verticalmente
        xlsWkHoja.Cells(iFila + 1, IColumna + 1).Borders.LineStyle = 1 'Estilo del borde y linea
    Next IColumna
     
    'Hacemos nuestros encabezados
    '    IColumna = (Grid2.Cols) - Rollos
    '    iFila = Abs(IColumna / 2)
    '    xlsWkHoja.Cells(3, 1) = "FechaCotizacion"
    '    xlsWkHoja.Cells(3, 1).HorizontalAlignment = 3
    '    xlsWkHoja.Cells(3, 1).VerticalAlignment = 2
    
    'Agregamos el Nombre del Agente una sola vez
        
    mi_recordset.MoveFirst
    xlsWkHoja.Cells(2, 5) = mi_recordset.Fields("NombreAgente")
    xlsWkHoja.Cells(2, 5).HorizontalAlignment = 3 'Centrar la celda horizontalmente
    xlsWkHoja.Cells(2, 5).VerticalAlignment = 2 'Centrar la celda verticalmente
    xlsWkHoja.Cells(2, 5).Borders.LineStyle = 1 'Estilo del borde y linea
    
    'Borramos las columnas que no deseamos _
     que aparezcan en nuestra hoja
    '    iFila = RegTot + 3
    '    For IColumna = 1 To Rollos
    '        xlsWkHoja.Columns(iFila).Delete Shift:=xlDown
    '    Next
    xlsWkHoja.Columns(1).Delete Shift:=xlDown
    '        xlsWkHoja.Columns(2).Delete Shift:=xlDown
    '        xlsWkHoja.Columns(16).Delete Shift:=xlDown
    '        xlsWkHoja.Columns(16).Delete Shift:=xlDown
    '        xlsWkHoja.Columns(16).Delete Shift:=xlDown
        
    'xlsWkHoja.Columns("B").Delete Shift:=xlDown
    'xlsWkHoja.Range("b2").Delete Shift:=xlDown
        
    'Eliminamos la fila de Consecutivos
    'MsgBox xlsWkHoja.Cells(5, 3)
    'xlsWkHoja.Rows(5).Delete Shift:=xlDown
     
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    xlsApp.UserControl = True
        
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
        
    'Cerramos nuestro recordset y lo descargamos de memoria
    mi_recordset.Close
    Set mi_recordset = Nothing
        
    'Se oculta la pantalla de status
    '    FProceso.Visible = False
        
    MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & "        Verifique su documento exportado", vbInformation + vbOKOnly, "Uniformes Altima"
    'Else
    '
    '    MsgBox "Debe Seleccionar un Agente", vbInformation + vbOKOnly, "Uniformes Altima"
    '
    'End If
  
End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Familia Genero
        vAgenteId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdImprimir_Click()

    Dim vsparametros As String
  
    vsparametros = vAgenteId
    ImprimirDocumento Me, 44, vsparametros
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Aplicar_skin Me
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    LlenaCombo1 0
    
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
  
    Set frmImprimirClientesxAgente = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Agentes
        vAgenteId = 0
        xQuery = "Execute ComboAgentes"
    End If
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Todos"
        .ItemData(.NewIndex) = 0
        .Text = "Todos"
        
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

