VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form CONSULTA_RECEPCION 
   Caption         =   "Consulta de Pedidos Cerrados x Fecha de Recepción"
   ClientHeight    =   6825
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11040
   Icon            =   "frmconsultafecharec.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   Picture         =   "frmconsultafecharec.frx":030A
   ScaleHeight     =   6825
   ScaleWidth      =   11040
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker DTP1 
      Height          =   255
      Left            =   6240
      TabIndex        =   0
      Top             =   960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174522369
      CurrentDate     =   38699
   End
   Begin VB.Frame FrGrilla 
      Appearance      =   0  'Flat
      BackColor       =   &H00A38D61&
      ForeColor       =   &H80000008&
      Height          =   5415
      Left            =   0
      TabIndex        =   5
      Top             =   1320
      Width           =   10935
      Begin MSDataGridLib.DataGrid GrQuery 
         Bindings        =   "frmconsultafecharec.frx":4D49
         Height          =   5055
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   8916
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         BackColor       =   13155752
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "NoPedido"
            Caption         =   "NoPedido"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Cliente"
            Caption         =   "                     Cliente"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "FechaRecepcion"
            Caption         =   "Fecha Recepcion"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "FechaEntrega"
            Caption         =   " Fecha Entrega"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "TotalPrendas"
            Caption         =   "TotalPrendas"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "TotalPersonas"
            Caption         =   "TotalPersonas"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Alignment       =   2
               ColumnWidth     =   945.071
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3495.118
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   1604.976
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               ColumnWidth     =   1500.095
            EndProperty
            BeginProperty Column04 
               Alignment       =   2
               ColumnWidth     =   1200.189
            EndProperty
            BeginProperty Column05 
               Alignment       =   2
               ColumnWidth     =   1305.071
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame PnBotones 
      BackColor       =   &H00C8BDA8&
      Height          =   975
      Left            =   7920
      TabIndex        =   4
      Top             =   120
      Width           =   3015
      Begin VB.CommandButton cmdInforme 
         BackColor       =   &H00C8BDA8&
         Caption         =   "Informe "
         Height          =   735
         Left            =   1080
         MouseIcon       =   "frmconsultafecharec.frx":4D5C
         MousePointer    =   99  'Custom
         Picture         =   "frmconsultafecharec.frx":4EBA
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   160
         Width           =   855
      End
      Begin VB.CommandButton CoCancelar 
         BackColor       =   &H00C8BDA8&
         Caption         =   "&Cancelar"
         Height          =   735
         Left            =   2040
         MouseIcon       =   "frmconsultafecharec.frx":534F
         MousePointer    =   99  'Custom
         Picture         =   "frmconsultafecharec.frx":5659
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   160
         Width           =   855
      End
      Begin VB.CommandButton CoSgtes 
         BackColor       =   &H00C8BDA8&
         Caption         =   "&Sgte"
         Height          =   735
         Left            =   120
         MouseIcon       =   "frmconsultafecharec.frx":5963
         MousePointer    =   99  'Custom
         Picture         =   "frmconsultafecharec.frx":5C6D
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   160
         Width           =   855
      End
   End
   Begin MSAdodcLib.Adodc Quno 
      Height          =   330
      Left            =   8640
      Top             =   1080
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"frmconsultafecharec.frx":5F77
      OLEDBString     =   $"frmconsultafecharec.frx":6001
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"frmconsultafecharec.frx":608B
      Caption         =   "Quno"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000000&
      BackStyle       =   0  'Transparent
      DataField       =   "Cliente"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   600
      Width           =   4215
   End
   Begin VB.Label Label2 
      BackColor       =   &H80000000&
      BackStyle       =   0  'Transparent
      DataField       =   "NoPedido"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Pedidos con Fecha de Recepcion:"
      Height          =   255
      Left            =   3720
      TabIndex        =   8
      Top             =   960
      Width           =   2535
   End
   Begin VB.Label Label4 
      BackColor       =   &H80000000&
      BackStyle       =   0  'Transparent
      DataField       =   "FechaRecepcion"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Pedidos Cerrados X Fecha de Recepción"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2040
      TabIndex        =   6
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "CONSULTA_RECEPCION"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************ PROGRAMA CONSULTA RECEPCIÓN ***************************'
'********************************************************************************'
'Descripción: Programa que sirve para realizar una busqueda de los pedidos que han
'             sido entregados del departamento de ventas a producción, es decir
'             todos aquellos pedidos capturados en la bd. tambien visualiza el reporte
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim CRITERIO       As String

Dim Greg           As Integer

Dim fechasiguiente As Integer

Dim Año1 As Integer

Dim Año As Integer

Dim objAccess As Access.Application

Private Sub CoCancelar_Click()
    'Cierra la ventana
    Unload Me
End Sub

Private Sub CoSgtes_Click()
    'Procedimiento que sirve para traer los registros del siguiente mes
    
    'Se saca el mes del DTP1
    Greg = Mid(DTP1, 4, 2)
    
    'Segun el mes que sea
    Select Case Greg
    
        Case 1
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 2
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 3
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 4
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 5
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 6
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 7
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 8
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 9
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 10
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 11
    
            'Se saca el mes inicial
            Greg = Format(DTP1, "mm")
            'Se aumenta un mes mas para la busqueda
            fechasiguiente = Greg + 1
            Año = Format(DTP1, "yyyy")
    
        Case 12
    
            'Se saca el siguiente año
            Año = Format(DTP1, "yyyy") + 1
            'Se asigna al primer mes del año
            fechasiguiente = 1
    
    End Select

    '
    'Consulta en Access
    '    CRITERIO = "SELECT NoPedido, FechaRecepcion" & _
    '                " From TCierrePed" & _
    '                " WHERE Format( FechaRecepcion, "mm")="05";"
    
    'Consulta en Visual basic para traer datos del mismo mes
    
    'ist131009
    '    CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
    '                ", FechaRecepcion, FechaEntrega" & _
    '                ", TotalPrendas, TotalPersonas " & _
    '                " FROM TCierrePed" & _
    '                " WHERE month(FechaRecepcion)=" & fechasiguiente & "" & _
    '                " AND Year(FechaRecepcion)=" & Año & ""
                
    CRITERIO = "Execute Consulta223 " & fechasiguiente & "," & Año
    
    'ist
    'Asignar la consulta al control Quno
    Quno.RecordSource = CRITERIO
    'Refrescar el Quno
    Quno.Refresh
    
    'Si hay registros
    If Quno.Recordset.RecordCount > 0 Then
        DTP1 = Quno.Recordset(2)
    Else
        'Si no hay registros
        MsgBox "No hay registros que mostrar", vbOKOnly, "Uniformes Altima"
        
        'ist131009
        '        CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
        '                ", FechaRecepcion, FechaEntrega" & _
        '                ", TotalPrendas, TotalPersonas " & _
        '                " FROM TCierrePed " & _
        '                " Order By FechaRecepcion"
                
        CRITERIO = "Execute Consulta224"
                
        'Asignar la consulta al control Quno
        Quno.RecordSource = CRITERIO
        'Refrescar el Quno
        Quno.Refresh
        DTP1 = Quno.Recordset(2)
    End If

End Sub

'Private Sub DTP1_Change()
'
'    'ist131009
'    'CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
'    '            ", FechaRecepcion, FechaEntrega" & _
'    '            ", TotalPrendas, TotalPersonas " & _
'    '            " FROM TCierrePed" & _
'    '            " WHERE FechaRecepcion ='" & DTP1 & "'"
'
'    CRITERIO = "Execute Consulta225 '" & DTP1 & "'"
'
'    'Asignar la consulta al control Quno
'    Quno.RecordSource = CRITERIO
'    'Refrescar el Quno
'    Quno.Refresh
'
'    'Si hay registros
'    If Quno.Recordset.RecordCount > 0 Then
'        DTP1 = Quno.Recordset(2)
'    Else
'        'Si no hay registros
'        MsgBox "No hay registros que mostrar", vbOKOnly, "Uniformes Altima"
'
'        'ist131009
'        '    CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
'        '            ", FechaRecepcion, FechaEntrega" & _
'        '            ", TotalPrendas, TotalPersonas " & _
'        '            " FROM TCierrePed " & _
'        '            " Order By FechaRecepcion"
'
'        CRITERIO = "Execute Consulta226"
'
'        'Asignar la consulta al control Quno
'        Quno.RecordSource = CRITERIO
'        'Refrescar el Quno
'        Quno.Refresh
'        DTP1 = Quno.Recordset(2)
'    End If
'
'End Sub

Private Sub DTP1_Click()

    'ist131009
    'CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
    '            ", FechaRecepcion, FechaEntrega" & _
    '            ", TotalPrendas, TotalPersonas " & _
    '            " FROM TCierrePed " & _
    '            " WHERE FechaRecepcion ='" & DTP1 & "'"
            
    CRITERIO = "Execute Consulta227 '" & DTP1 & "'"

    'Asignar la consulta al control Quno
    Quno.RecordSource = CRITERIO
    'Refrescar el Quno
    Quno.Refresh

    'Si hay registros
    If Quno.Recordset.RecordCount > 0 Then
        DTP1 = Quno.Recordset(2)
    Else
        'Si no hay registros
        MsgBox "No hay registros que mostrar", vbOKOnly, "Uniformes Altima"
    
        'ist131009
        '    CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
        '            ", FechaRecepcion, FechaEntrega" & _
        '            ", TotalPrendas, TotalPersonas " & _
        '            " FROM TCierrePed " & _
        '            " Order By FechaRecepcion"
            
        CRITERIO = "Execute Consulta228"
    
        'Asignar la consulta al control Quno
        Quno.RecordSource = CRITERIO
        'Refrescar el Quno
        Quno.Refresh
        DTP1 = Quno.Recordset(2)
    End If

End Sub

Private Sub DTP1_Validate(Cancel As Boolean)
    'ist131009
    'CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
    '        ", FechaRecepcion, FechaEntrega" & _
    '        ", TotalPrendas, TotalPersonas " & _
    '        " FROM TCierrePed" & _
    '        " WHERE FechaRecepcion ='" & DTP1 & "'"

    CRITERIO = "Execute Consulta229 '" & DTP1 & "'"

    'Asignar la consulta al control Quno
    Quno.RecordSource = CRITERIO
    'Refrescar el Quno
    Quno.Refresh

    'Si hay registros
    If Quno.Recordset.RecordCount > 0 Then
        DTP1 = Quno.Recordset(2)
    Else
        'Si no hay registros
        MsgBox "No hay registros que mostrar", vbOKOnly, "Uniformes Altima"
    
        'IST131009
        '    CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
        '            ", FechaRecepcion, FechaEntrega" & _
        '            ", TotalPrendas, TotalPersonas " & _
        '            " FROM TCierrePed " & _
        '            " Order By FechaRecepcion"

        CRITERIO = "Execute Consulta230"
            
        'Asignar la consulta al control Quno
        Quno.RecordSource = CRITERIO
        'Refrescar el Quno
        Quno.Refresh
        DTP1 = Quno.Recordset(2)
    End If

End Sub

Private Sub cmdinforme_Click()
    'Procedimiento que sirve para ver el reporte de los pedidos recibidos

    Dim MyDate As String

    Do
        MyDate = InputBox("Ingresa una fecha en formato DD/MM/AA")

        If IsDate(MyDate) Then
            MyDate = Format(MyDate, "DD/MM/YYYY")
        Else
            MsgBox "Debes ingresar una fecha especifica", vbCritical, "Fecha Erronea"
        End If

    Loop Until IsDate(MyDate) Or Trim(MyDate) = ""

    If Trim(MyDate) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else
    
        Set objAccess = New Access.Application

        On Error Resume Next

        With objAccess
            '.OpenCurrentDatabase ("\\Produccion2\BASE ALTIMA\ALTIMA EN UNIFORMES.mdb")
            'ist10909 .OpenCurrentDatabase ("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb"), False
            .OpenCurrentDatabase (Path_BD_Reportes), False
            '.OpenCurrentDatabase (App.Path & "\REPORTES.mdb"), False
            .Visible = False
            .DoCmd.OpenReport "ICierrePed", acViewPreview, , "[TCierrePed.FechaRecepcion]='" & MyDate & "'"
            .DoCmd.Maximize
            .Application.Visible = True
        End With

        'Liberamos la referencia
        Set objAccess = Nothing
    
    End If

    ''Se asignan los parametros para ver el reporte de acuerdo al DTP1
    'DE1.Commands("CM1_Grouping").Parameters("FecRec").Value = DTP1
    ''Se muestra el Reporte
    'DRPC.Show vbModal
    ''DRPC.Refresh
    ''Se cierra el reporte
    'DE1.rsCM1_Grouping.Close
    'Set DE1 = Nothing
    'Set DRPC = Nothing

    'deBaseX.rsClientes_Grouping.Open
    'rptCliente.Show vbModal
    'deBaseX.rsClientes_Grouping.Close
    'Set deBaseX = Nothing
    'Set rptCliente = Nothing
End Sub

Private Sub Form_Load()
    'Provider=SQLOLEDB.1;Data Source=192.168.0.241\Altima;Network Library=DBMSSOCN;Initial Catalog=Altima;User ID=sa;Password=admin@sql123;
    Quno.ConnectionString = Cad_Conexion_DB 'ist141009
    Quno.RecordSource = "Execute Consulta259" 'ist141009
    
    DTP1 = Quno.Recordset(2)
End Sub

Private Sub GrQuery_Click()

    If Quno.Recordset.BOF = False Or Quno.Recordset.EOF = False Then
        DTP1 = Quno.Recordset(2)
    Else
        MsgBox "No hay registros que mostrar", vbOKOnly, "Uniformes Altima"
    
        'ist131009
        '    CRITERIO = "SELECT NoPedido, NomCliente AS Cliente" & _
        '            ", FechaRecepcion, FechaEntrega" & _
        '            ", TotalPrendas, TotalPersonas " & _
        '            " FROM TCierrePed " & _
        '            " Order By FechaRecepcion"
            
        CRITERIO = "Execute Consulta231"
    
        'Asignar la consulta al control Quno
        Quno.RecordSource = CRITERIO
        'Refrescar el Quno
        Quno.Refresh
        DTP1 = Quno.Recordset(2)
    End If

End Sub
