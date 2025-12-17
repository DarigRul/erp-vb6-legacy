VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Cambiosfechas 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   4635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9060
   Icon            =   "Cambiosfechas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4635
   ScaleWidth      =   9060
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check3 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Pagaron Anticipo?"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   5160
      TabIndex        =   18
      Top             =   1800
      Width           =   1935
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cambiosfechas.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "Cambiosfechas.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Salir de la Ventana"
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cambiosfechas.frx":091E
      MousePointer    =   99  'Custom
      Picture         =   "Cambiosfechas.frx":0C28
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Guardar un Registro"
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cambiosfechas.frx":10EF
      MousePointer    =   99  'Custom
      Picture         =   "Cambiosfechas.frx":13F9
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Buscar un Registro"
      Top             =   1560
      Width           =   855
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3082
         SubFormatType   =   0
      EndProperty
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   6960
      TabIndex        =   7
      Top             =   2520
      Width           =   2055
   End
   Begin VB.TextBox text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2880
      TabIndex        =   1
      Top             =   1800
      Width           =   2055
   End
   Begin VB.TextBox text2 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      IMEMode         =   3  'DISABLE
      Left            =   2880
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   2520
      Width           =   2055
   End
   Begin MSComCtl2.DTPicker dt3 
      Height          =   375
      Left            =   2880
      TabIndex        =   4
      Top             =   3120
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   176553985
      CurrentDate     =   38645
   End
   Begin MSComCtl2.DTPicker dt2 
      Height          =   375
      Left            =   6960
      TabIndex        =   5
      Top             =   3120
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   176553985
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   375
      Left            =   6960
      TabIndex        =   6
      Top             =   3840
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   176553985
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   2880
      TabIndex        =   12
      Top             =   3840
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   176553985
      CurrentDate     =   38645
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   240
      Picture         =   "Cambiosfechas.frx":193C
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   23
      Top             =   1680
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   360
      Picture         =   "Cambiosfechas.frx":1C46
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   24
      Top             =   2760
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Cambiosfechas.frx":2189
      Top             =   0
   End
   Begin VB.Label Label10 
      Caption         =   "Label10"
      Height          =   255
      Left            =   7920
      TabIndex        =   22
      Top             =   1320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   255
      Left            =   7920
      TabIndex        =   21
      Top             =   840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   255
      Left            =   7920
      TabIndex        =   20
      Top             =   480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   7920
      TabIndex        =   19
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cambio de Fechas  de Entrega y Recepción de Pedido"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   12
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   735
      Left            =   2160
      TabIndex        =   17
      Top             =   600
      Width           =   6855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Recepción"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1200
      TabIndex        =   13
      Top             =   3960
      Width           =   1695
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Toma de Tallas:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   5160
      TabIndex        =   11
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Anticipo:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   5160
      TabIndex        =   10
      Top             =   3240
      Width           =   1695
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Dias de Entrega:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   5160
      TabIndex        =   9
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Entrega:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1200
      TabIndex        =   8
      Top             =   3240
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1200
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Acceso:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1200
      TabIndex        =   2
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Image Image2 
      Height          =   975
      Left            =   120
      Picture         =   "Cambiosfechas.frx":23BD
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "Cambiosfechas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA PEDIDO ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para cambiar las fechas de Entrega y Recepcion
'             del pedido.
'
'Observaciones: La información se modifica en las tablas TPedidos y TCierrePed
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Dim mi_comando   As Command

'IST021009 Dim mi_conexion As Connection
'IST021009 Dim mi_recordset As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim registro     As Integer

Dim NuevaFecha   As Date

Dim dias         As Integer

Dim Año As Integer

Dim Año1 As Integer

Dim FechaEntrega As Date

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'IST021009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'IST021009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Cambio de Fechas"
    
    Text2.Text = ""
    Text1.Text = ""
    Text6.Text = ""
    Check3.value = 0
    dt1.value = Date
    dt2.value = Date
    dt3.value = Date
    DTPicker1.value = Date
    Text1.MaxLength = 15
    Text2.MaxLength = 15
    Text6.MaxLength = 3
    Check3.value = 0
    cmdBuscar.Enabled = True
    cmdGuardar.Enabled = False
    cmdCerrar.Enabled = True
    Text1.Locked = False
    Text2.Locked = True
    Text6.Locked = True
    dt1.Enabled = False
    dt2.Enabled = False
    dt3.Enabled = False
    DTPicker1.Enabled = False
    Check3.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set Cambiosfechas = Nothing
End Sub

Private Sub cmdBuscar_Click()
    
    'Consulta para Saber Si el Expediente no esta & _
     ya cerrado por produccion
    Set mi_recordset = New ADODB.Recordset
    
    'ist021009
    '    mi_recordset.ActiveConnection = mi_conexion
    '    mi_recordset.CursorLocation = adUseClient
    '    mi_recordset.CursorType = adOpenForwardOnly
    '    mi_recordset.LockType = adLockReadOnly
    '    mi_recordset.Source = "SELECT NoPedido" & _
    '    " FROM TCierrePed" & _
    '    " WHERE NoPedido = '" & text1.Text & "'"
    '    mi_recordset.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute VerificaExpedienteProduccion '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    'Si ya esta cerrado
    If Not mi_recordset.BOF Then
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Text1.Text = "" Then
            MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
            Text1.SetFocus
        Else

            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
                'Consulta para traer los datos de acuerdo al No de Pedido
                Set mi_recordset = New ADODB.Recordset
                    
                'ist021009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT P.FechaTomaTalla, P.FechaAnticipo" & _
                '                      ", P.FechaEntrega, P.DiasEntrega, PC.FechaRecepcion" & _
                '                      " FROM TPedidos AS P, TCierrePed PC" & _
                '                      " WHERE P.NoPedido=PC.NoPedido" & _
                '                      " AND P.NoPedido='" & text1.Text & "'"
                '                    '  mi_recordset.Close
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute BuscaNumPedido '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                
                'Si no hay datos
                If mi_recordset.BOF Then
                    MsgBox "El Pedido No: " & Text1.Text & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                    Text1.SetFocus
                    mi_recordset.Close
                Else
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El Expediente ya esta cerrado
                    Text1.Locked = True
                    
                    'Llena los datos de la consulta en cada control
                    'On Error Resume Next
                    Text6 = mi_recordset("DiasEntrega").value
                    dt1 = mi_recordset("FechaTomaTalla").value
                    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                    
                    dt3 = mi_recordset("FechaEntrega").value
                    dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(dt3, "dddd, d mmmm yyyy")
                        
                    Set Label10.DataSource = mi_recordset
                    Label10.DataField = "FechaAnticipo"
                    
                    If Label10 <> "S/Anticipo" Then
                        dt2 = Label10
                        Check3.value = 1
                    Else
                        Check3.value = 0
                    End If
                    
                    DTPicker1 = mi_recordset("FechaRecepcion").value
                    DTPicker1.ToolTipText = "La Fecha de Entrega es el: " & Format(DTPicker1, "dddd, d mmmm yyyy")
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    cmdGuardar.Enabled = True
                    cmdCerrar.Enabled = True
                    Text2.Locked = False
                    Text6.Locked = True
                    dt1.Enabled = False
                    dt2.Enabled = False
                    dt3.Enabled = True
                    DTPicker1.Enabled = True
                    Check3.Enabled = False
                    
                End If
            
                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                'Cambiar las propiedades de los controles
                Text2.Text = ""
                Text1.Text = ""
                Text6.Text = ""
                Check3.value = 0
                dt1.value = Date
                dt2.value = Date
                dt3.value = Date
                DTPicker1.value = Date
                cmdBuscar.Enabled = True
                cmdGuardar.Enabled = False
                cmdCerrar.Enabled = True
                dt1.Enabled = False
                dt2.Enabled = False
                dt3.Enabled = False
                DTPicker1.Enabled = False
                Check3.Enabled = False
                Text1.Locked = False
                Text2.Locked = True
                Text6.Locked = True
                Text1.SetFocus
            End If
        End If

    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        MsgBox "El pedido aun no esta cerrado" & vbCrLf & "          ¡ Cierra el pedido para hacer este procedimiento !", vbCritical, "Uniformes Altima"
        Text1.SetFocus
    End If

End Sub

Private Sub cmdGuardar_Click()
    
    Dim DiasProduccion   As Integer, DiasAnticipo As Integer, DiasTomaTalla As Integer

    Dim DiasEstablecidos As Integer

    Dim DiasDiferencia   As Integer, DiasDifAnt As Integer, DiasDifTallas As Integer

    Dim FechaRecibido    As Date, FechaTomaTalla As Date

    Dim FechaEntrega     As Date, FechaAnticipo As Date

    'variables
    DiasProduccion = 0
    DiasEstablecidos = 0
    DiasDiferencia = 0
    DiasAnticipo = 0
    DiasTomaTalla = 0
    DiasDifAnt = 0
    DiasDifTallas = 0
    
    'Condiciones
    If Text2.Text = "" Then
        MsgBox "Introduce la clave de acceso"
        Text2.SetFocus

        Exit Sub
    
    Else
        'Consulta para saber si el password para cerrar & _
         un expediente es valido
        Set mi_recordset = New ADODB.Recordset
        
        'ist021009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT IdPassword" & _
        '            " FROM TUsuario" & _
        '            " WHERE IdPassword='" & text2.Text & "'" & _
        '            " AND IdUsuario='CierreExp';"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute ValidarCierreExpediente '" & Text2.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label11.DataSource = mi_recordset
        Label11.DataField = "Clave"
        Label11 = Label11
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'La clave de accesso es incorrecta
        If Label11 = "" Then
            MsgBox "La clave de Acceso no es valida, Introduce la clave correcta o pidesela a tu Administrador", vbCritical, "Acceso no Autorizado"
            Text2.Text = ""
            Text2.SetFocus
        Else
                
            'Consulta para traer el No. Max de Prendas & _
             y el No. Max de Personas del pedido
            Set mi_recordset = New ADODB.Recordset
    
            'ist021009
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = "SELECT MAX(PM.Consec) AS TotalPrendas" & _
            '                ", MAX(PE.NoFolio) AS TotalFolios" & _
            '                " FROM TPedidos AS P, TPedXMod AS PM" & _
            '                ", TPersonal AS PE" & _
            '                " WHERE P.NoPedido=PM.NoPedido" & _
            '                " AND P.NoPedido=PE.NoPedido" & _
            '                " AND P.NoPedido='" & text1.Text & "';"
            '                .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute CantidadesPedido '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
            
            Set Label4.DataSource = mi_recordset
            Label4.DataField = "TotalPrendas"
            Label4 = Label4
            Set Label5.DataSource = mi_recordset
            Label5.DataField = "TotalFolios"
            Label5 = Label5
            
            mi_recordset.Close
            Set mi_recordset = Nothing
                
            'Seleccionar el dia de acuerdo a la fecha
            Select Case Weekday(DTPicker1)

                Case vbSunday       '   1   Domingo

                Case vbMonday       '   2   Lunes

                Case vbTuesday      '   3   Martes

                Case vbWednesday    '   4   Miércoles

                Case vbThursday     '   5   Jueves

                Case vbFriday       '   6   Viernes

                Case vbSaturday     '   7   Sábado
            End Select
            
            'Si el dia cae en sabado aumentar 2 dias mas
            If Format$(DTPicker1.value, "dddd") = "Sábado" Then
                FechaRecibido = DateAdd("D", 2, DTPicker1.value)
                FechaRecibido = Format$(FechaRecibido, "dd/mm/yyyy")
                
                'Si el dia cae en domingo aumentar 1 dia mas
            ElseIf Format$(DTPicker1.value, "dddd") = "Domingo" Then
                FechaRecibido = DateAdd("D", 1, DTPicker1.value)
                FechaRecibido = Format$(FechaRecibido, "dd/mm/yyyy")
                
                'Si el dia es normal solo se da formato
            Else
                FechaRecibido = Format$(DTPicker1.value, "dd/mm/yyyy")
                FechaTomaTalla = Format$(dt1.value, "dd/mm/yyyy")
                
                If Check3.value = 0 Then
                    
                Else
                    FechaAnticipo = Format$(dt2.value, "dd/mm/yyyy")
                End If
                
            End If
            
            'Sacar dias de produccion de la fecha de & _
             recepcion a la fecha de entrega
            DiasProduccion = DateDiff("d", DTPicker1.value, dt3.value)
            
            'Sacar dias de anticipo de la fecha de & _
             recepcion a la fecha de entrega

            If Check3.value = 0 Then
                DiasAnticipo = 0
            Else
                DiasAnticipo = DateDiff("d", dt2.value, dt3.value)
            End If
            
            DiasTomaTalla = DateDiff("d", dt1.value, dt3.value)
            
            'Si las personas son <= 60, los dias & _
             establecidos son 60

            If Label5 <= 60 Then
                DiasEstablecidos = 60
            
                'Si las personas son => 60, los dias & _
                 establecidos son 90
            ElseIf Label5 >= 61 Then
                DiasEstablecidos = 90
            End If
            
            'Dias de diferencia de produccion
            DiasDiferencia = (DiasProduccion + 7) - DiasEstablecidos
            
            'Dias de diferencia de FechaAnticipo a la entrega
            DiasDifAnt = DiasAnticipo - DiasEstablecidos
            
            'Dias de diferencia de FechaTomaTalla a la entrega
            DiasDifTallas = DiasTomaTalla - DiasEstablecidos
            
            'Insertar los datos del cierre del expediente
            Dim registro As Integer
            
            'ist021009
            '            If Check3.Value = 1 Then
            '
            '                'Comando que actualiza un registro
            '                Set mi_comando = New ADODB.Command
            '                'On Error Resume Next
            '                mi_comando.ActiveConnection = mi_conexion
            '                mi_comando.CommandText = "Update TPedidos" & _
            '                " SET FechaEntrega='" & dt3.Value & "'" & _
            '                ", FechaAnticipo='" & dt2.Value & "'" & _
            '                ", FechaTomaTalla='" & dt1.Value & "'" & _
            '                ", DiasEntrega=" & Text6.Text & "" & _
            '                " WHERE NoPedido ='" & text1.Text & "'"
            '                mi_comando.CommandType = adCmdText
            '                mi_comando.Execute registro
            '
            '                Set mi_comando = Nothing
            '
            '
            '                'Comando que actualiza un registro
            '                Set mi_comando = New ADODB.Command
            '                'On Error Resume Next
            '                mi_comando.ActiveConnection = mi_conexion
            '                mi_comando.CommandText = "Update TCierrePed" & _
            '                " SET FechaRecepcion='" & DTPicker1.Value & "'" & _
            '                ", FechaEntrega='" & dt3.Value & "'" & _
            '                ", DiasProduccion=" & DiasProduccion & "" & _
            '                ", DiasEstablecidos=" & DiasEstablecidos & "" & _
            '                ", DiasDiferencia=" & DiasDiferencia & "" & _
            '                ", TotalPrendas=" & Label4 & "" & _
            '                ", TotalPersonas=" & Label5 & "" & _
            '                ", FechaAnticipo='" & dt2.Value & "'" & _
            '                ", FechaTomaTallas='" & dt1.Value & "'" & _
            '                ", DiasAnticipo=" & DiasAnticipo & "" & _
            '                ", DiasTomaTalla=" & DiasTomaTalla & "" & _
            '                ", DiasDifAnt=" & DiasDifAnt & "" & _
            '                ", DiasDifTallas=" & DiasDifTallas & "" & _
            '                " WHERE NoPedido ='" & text1.Text & "'"
            '                mi_comando.CommandType = adCmdText
            '                mi_comando.Execute registro
            '
            '                Set mi_comando = Nothing
            '
            '            ElseIf Check3.Value = 0 Then
            '
            '                'Comando que actualiza un registro
            '                Set mi_comando = New ADODB.Command
            '                'On Error Resume Next
            '                mi_comando.ActiveConnection = mi_conexion
            '                mi_comando.CommandText = "Update TPedidos" & _
            '                " SET FechaEntrega='" & dt3.Value & "'" & _
            '                ", FechaAnticipo='S/Anticipo'" & _
            '                ", FechaTomaTalla='" & dt1.Value & "'" & _
            '                ", DiasEntrega=" & Text6.Text & "" & _
            '                " WHERE NoPedido ='" & text1.Text & "'"
            '                mi_comando.CommandType = adCmdText
            '                mi_comando.Execute registro
            '
            '                Set mi_comando = Nothing
            '
            '                'Comando que actualiza un registro
            '                Set mi_comando = New ADODB.Command
            '                'On Error Resume Next
            '                mi_comando.ActiveConnection = mi_conexion
            '                mi_comando.CommandText = "Update TCierrePed" & _
            '                " SET FechaRecepcion='" & DTPicker1.Value & "'" & _
            '                ", FechaEntrega='" & dt3.Value & "'" & _
            '                ", DiasProduccion=" & DiasProduccion & "" & _
            '                ", DiasEstablecidos=" & DiasEstablecidos & "" & _
            '                ", DiasDiferencia=" & DiasDiferencia & "" & _
            '                ", TotalPrendas=" & Label4 & "" & _
            '                ", TotalPersonas=" & Label5 & "" & _
            '                ", FechaAnticipo='S/Anticipo'" & _
            '                ", FechaTomaTallas='" & dt1.Value & "'" & _
            '                ", DiasAnticipo=" & DiasAnticipo & "" & _
            '                ", DiasTomaTalla=" & DiasTomaTalla & "" & _
            '                ", DiasDifAnt=" & DiasDifAnt & "" & _
            '                ", DiasDifTallas=" & DiasDifTallas & "" & _
            '                " WHERE NoPedido ='" & text1.Text & "'"
            '                mi_comando.CommandType = adCmdText
            '                mi_comando.Execute registro
            '
            '                Set mi_comando = Nothing
            '
            '            End If
            
            'ist051009
            'Comando que actualiza un registro
            
            If Check3.value = 1 Then
                XSQL = "Execute ActualizaFechasExpediente "
                XSQL = XSQL & "'" & Text1.Text & "',"
                XSQL = XSQL & "'" & Format(dt3.value, "yyyymmdd") & "',"
                XSQL = XSQL & "'" & Format(dt2.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(dt1.value, "yyyymmdd") & "',"
                XSQL = XSQL & "" & Text6.Text & ","
              
                XSQL = XSQL & "'" & Format(DTPicker1.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(dt3.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasProduccion & ","
                XSQL = XSQL & "" & DiasEstablecidos & ","
                XSQL = XSQL & "" & DiasDiferencia & ","
                XSQL = XSQL & "" & Label4 & ","
                XSQL = XSQL & "" & Label5 & ","
                XSQL = XSQL & "'" & Format(dt2.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(dt1.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasAnticipo & ","
                XSQL = XSQL & "" & DiasTomaTalla & ","
                XSQL = XSQL & "" & DiasDifAnt & ","
                XSQL = XSQL & "" & DiasDifTallas & ""
            ElseIf Check3.value = 0 Then
                XSQL = "Execute ActualizaFechasExpediente "
                XSQL = XSQL & "'" & Text1.Text & "',"
                XSQL = XSQL & "'" & Format(dt3.value, "yyyymmdd") & "',"
                XSQL = XSQL & "'S/Anticipo',"
                XSQL = XSQL & "'" & Format(dt1.value, "yyyymmdd") & "',"
                XSQL = XSQL & "" & Text6.Text & ","
              
                XSQL = XSQL & "'" & Format(DTPicker1.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(dt3.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasProduccion & ","
                XSQL = XSQL & "" & DiasEstablecidos & ","
                XSQL = XSQL & "" & DiasDiferencia & ","
                XSQL = XSQL & "" & Label4 & ","
                XSQL = XSQL & "" & Label5 & ","
                XSQL = XSQL & "'S/Anticipo',"
                XSQL = XSQL & "'" & Format(dt1.value, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasAnticipo & ","
                XSQL = XSQL & "" & DiasTomaTalla & ","
                XSQL = XSQL & "" & DiasDifAnt & ","
                XSQL = XSQL & "" & DiasDifTallas & ""
            End If
            
            Set mi_comando = New ADODB.Command
            'On Error Resume Next
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = XSQL
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro

            Set mi_comando = Nothing
            registro = 0
            Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
            
            If registro > 0 Then
                MsgBox "Se han modificado las fechas satisfactoriamente", vbInformation, "Uniformes Altima"
                
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                'Cambiar las propiedades de los controles
                Text2.Text = ""
                Text1.Text = ""
                Text6.Text = ""
                Check3.value = 0
                dt1.value = Date
                dt2.value = Date
                dt3.value = Date
                DTPicker1.value = Date
                cmdBuscar.Enabled = True
                cmdGuardar.Enabled = False
                cmdCerrar.Enabled = True
                dt1.Enabled = False
                dt2.Enabled = False
                dt3.Enabled = False
                DTPicker1.Enabled = False
                Check3.Enabled = False
                Text1.Locked = False
                Text2.Locked = True
                Text6.Locked = True
                Text1.SetFocus
            Else
                MsgBox "Las modificaciones no se efectuaron, por favor verifique con su administrador", vbCritical, "Cierre de Expediente"
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                'Cambiar las propiedades de los controles
                Text2.Text = ""
                Text1.Text = ""
                Text6.Text = ""
                Check3.value = 0
                dt1.value = Date
                dt2.value = Date
                dt3.value = Date
                DTPicker1.value = Date
                cmdBuscar.Enabled = True
                cmdGuardar.Enabled = False
                cmdCerrar.Enabled = True
                dt1.Enabled = False
                dt2.Enabled = False
                dt3.Enabled = False
                DTPicker1.Enabled = False
                Check3.Enabled = False
                Text1.Locked = False
                Text2.Locked = True
                Text6.Locked = True
                Text1.SetFocus
            End If
        End If
    End If
    
End Sub

Private Sub cmdCerrar_Click()
    
    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Cierra la conexion a la bd y cierra la ventana
        mi_conexion.Close
        Unload Me
    End If
    
End Sub

Public Sub CalculaFechaAnticipo()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso vamos a calcular & _
     la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
    
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt2)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el di de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
        
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaTomaTalla()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso calculamos la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt1)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    Select Case DiaMes
            'Seleccionar un caso de acuerdo al dia de la fecha & _
             , esto es por si el dia que estan escogiendo cae en & _
             un dia festivo este se recorra un dia mas

        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaEntregaA()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt2)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaEntregaT()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Toma de Tallas.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt1)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt3_Change()

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Private Sub dt3_validate(KeepFocus As Boolean)

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub
