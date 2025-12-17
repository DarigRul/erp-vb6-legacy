VERSION 5.00
Begin VB.Form CATALOGO_DE_PROCESOS 
   Caption         =   "Catalogo de Procesos"
   ClientHeight    =   7560
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10500
   Icon            =   "frmprocesos.frx":0000
   LinkTopic       =   "Form1"
   Picture         =   "frmprocesos.frx":9F8A
   ScaleHeight     =   7560
   ScaleWidth      =   10500
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.OptionButton Option2 
      BackColor       =   &H80000000&
      Caption         =   "Buscar por descripción"
      Height          =   375
      Left            =   3120
      TabIndex        =   9
      Top             =   6480
      Width           =   2775
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H80000000&
      Height          =   285
      Left            =   2520
      TabIndex        =   0
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H80000000&
      Height          =   285
      Left            =   2520
      TabIndex        =   1
      Top             =   2640
      Width           =   2175
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H80000000&
      Height          =   615
      Index           =   3
      Left            =   3840
      Picture         =   "frmprocesos.frx":2A360C
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   3480
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H80000000&
      Height          =   615
      Index           =   2
      Left            =   3120
      Picture         =   "frmprocesos.frx":2A3A4E
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   3480
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H80000000&
      Height          =   615
      Index           =   0
      Left            =   1680
      Picture         =   "frmprocesos.frx":2A3E90
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3480
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H80000000&
      Height          =   615
      Index           =   1
      Left            =   2400
      Picture         =   "frmprocesos.frx":2A42D2
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3480
      Width           =   615
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H80000000&
      Caption         =   "&Informe"
      Height          =   735
      Left            =   5040
      Picture         =   "frmprocesos.frx":2A4714
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H80000000&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   240
      Picture         =   "frmprocesos.frx":2A4BA9
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3360
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H80000000&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   240
      Picture         =   "frmprocesos.frx":2A4FFF
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H80000000&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   240
      Picture         =   "frmprocesos.frx":2A5499
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H80000000&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   5040
      Picture         =   "frmprocesos.frx":2A5960
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1200
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H80000000&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   5040
      Picture         =   "frmprocesos.frx":2A5DCC
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3360
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H80000000&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   6480
      Picture         =   "frmprocesos.frx":2A60D6
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   5880
      Width           =   855
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H80000000&
      Caption         =   "Buscar una tela por criterio"
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   4800
      Width           =   2415
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H80000000&
      Height          =   375
      Left            =   3120
      TabIndex        =   10
      Top             =   5520
      Width           =   2775
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H80000000&
      Caption         =   "Buscar por clave"
      Height          =   375
      Left            =   3120
      TabIndex        =   8
      Top             =   6000
      Width           =   2775
   End
   Begin VB.Image Image7 
      Height          =   765
      Left            =   0
      Picture         =   "frmprocesos.frx":2A6619
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1680
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      Height          =   255
      Left            =   1440
      TabIndex        =   20
      Top             =   1920
      Width           =   975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   1440
      TabIndex        =   19
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   3840
      TabIndex        =   18
      Top             =   1920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      BackStyle       =   0  'Transparent
      Caption         =   "MAESTRO DE PROCESOS"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2160
      TabIndex        =   12
      Top             =   120
      Width           =   6255
   End
   Begin VB.Image Image1 
      Height          =   14115
      Left            =   4440
      Picture         =   "frmprocesos.frx":2AB90F
      Top             =   -240
      Width           =   6855
   End
End
Attribute VB_Name = "CATALOGO_DE_PROCESOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim objAccess As Access.Application
Dim mi_comando As Command
Dim mi_conexion As Connection
Dim mi_recordset As Recordset
Dim mi_parametro As ADODB.Parameter
Dim query As String
Dim MAXIMO As Integer

Private Sub Form_Load()
    Set mi_conexion = New ADODB.Connection
    mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"
    mi_conexion.Open
    
    Set mi_recordset = New ADODB.Recordset
    
    With mi_recordset
        .ActiveConnection = mi_conexion
        .CursorLocation = adUseClient
        .CursorType = adOpenStatic
        .LockType = adLockOptimistic
        .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
        .Open Options:=adCmdText
    End With
    
    If mi_recordset.RecordCount > 0 Then
    llenadatos
    mi_recordset.Close
    End If
    
    Text1.Enabled = False
    Text2.Enabled = False
    Text3.Enabled = False
    Option1.Enabled = False
    Option1.Value = True
    Option2.Enabled = False
    cmdBuscar.Enabled = False
    Text1.MaxLength = 7
    Text2.MaxLength = 40
    End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_DE_PROCESOS = Nothing
End Sub

Public Sub llenadatos()
    Text1 = mi_recordset("CveProceso").Value
    Text2 = mi_recordset("DesProceso").Value
End Sub

Private Sub cmdAgregar_Click()
  If left(cmdAgregar.Caption, 8) = "&Agregar" Then
        'Añadir nuevo registro
        Set mi_recordset = New ADODB.Recordset
    
        query = "SELECT MAX(CveProceso)+1 AS MAXIMO FROM TProcesos"
    
        With mi_recordset
            .ActiveConnection = mi_conexion
            .CursorLocation = adUseClient
            .CursorType = adOpenForwardOnly
            .LockType = adLockReadOnly
            .Source = query
        End With
        mi_recordset.Open Options:=adCmdText
    
        Text1 = mi_recordset("MAXIMO").Value
        mi_recordset.Close
        
        'cambiar de nombre este botón
        cmdAgregar.Caption = "Cancelar"
        
        Text1.Enabled = False
        Text2.Enabled = True
        Text2.Text = ""
        Text2.SetFocus
        cmdModificar.Enabled = False
        cmdEliminar.Enabled = False
        cmdInforme.Enabled = False
        cmdCerrar.Enabled = False
        Check1.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
    Else
    cmdAgregar.Caption = "&Agregar"
    Text1.Text = ""
    Text1.Enabled = False
    Text2.Enabled = False
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdInforme.Enabled = True
    cmdCerrar.Enabled = True
    Check1.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
    Text2.Text = ""
    
        Set mi_recordset = New ADODB.Recordset
        
        With mi_recordset
            .ActiveConnection = mi_conexion
            .CursorLocation = adUseClient
            .CursorType = adOpenStatic
            .LockType = adLockOptimistic
            .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
            .Open Options:=adCmdText
        End With
        
        If mi_recordset.RecordCount > 0 Then
        llenadatos
        mi_recordset.Close
        End If
    End If
End Sub

Private Sub cmdBuscar_Click()
    If Text3.Text <> "" Then
        
        If Option1.Value = True Then
            
            If IsNumeric(Text3) Then
            Set mi_recordset = New ADODB.Recordset
    
            With mi_recordset
                .ActiveConnection = mi_conexion
                .CursorLocation = adUseClient
                .CursorType = adOpenStatic
                .LockType = adLockOptimistic
                .Source = "SELECT  CveProceso, DesProceso FROM TProcesos WHERE CveProceso = " & Text3 & ""
                .Open Options:=adCmdText
                
            End With
        
                If mi_recordset.BOF Then
                    MsgBox "El numero de proceso que busca no existe", vbCritical, "Error al realizar la busqueda"
                    Check1.Value = False
                    mi_recordset.Close
                Else
                llenadatos
                Check1.Value = False
                mi_recordset.Close
                End If
            Else
            MsgBox "El numero de proceso debe ser numerico", vbCritica, "Error al realizar la busqueda"
            Check1.Value = False
            End If
        Else
            If Option2.Value = True Then
            Set mi_recordset = New ADODB.Recordset
            With mi_recordset
                .ActiveConnection = mi_conexion
                .CursorLocation = adUseClient
                .CursorType = adOpenStatic
                .LockType = adLockOptimistic
                .Source = "SELECT  CveProceso, DesProceso FROM TProcesos WHERE (DesProceso LIKE '" & Text3 & "%')"
                .Open Options:=adCmdText
            End With
                
                If mi_recordset.BOF Then
                MsgBox "El proceso que busca no existe", vbCritical, "Error al realizar la busqueda"
                Check1.Value = False
                mi_recordset.Close
                Else
                llenadatos
                Check1.Value = False
                mi_recordset.Close
                End If
            End If
        End If
    Else
    MsgBox "Introduce algún parametro de busqueda", vbInformation + vbOKOnly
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
        
    Else
        If cmdAgregar.Enabled = True Then
        Set mi_recordset = New ADODB.Recordset
        query = "SELECT CveProceso FROM TProcesos WHERE CveProceso = " & Text1.Text & ""
        
        mi_recordset.ActiveConnection = mi_conexion
        mi_recordset.CursorLocation = adUseClient
        mi_recordset.CursorType = adOpenForwardOnly
        mi_recordset.LockType = adLockReadOnly
        mi_recordset.Source = query
        mi_recordset.Open Options:=adCmdText
        
        Set Label13.DataSource = mi_recordset
        Label13.DataField = "CveProceso"
        mi_recordset.Close
        
            If Label13 = "" Then
                
                Dim Registro As Integer
                Set mi_comando = New ADODB.Command
                On Error Resume Next
                query = "INSERT INTO TProcesos (CveProceso, DesProceso) VALUES(" & Text1.Text & ",'" & Text2.Text & "')"
                mi_comando.ActiveConnection = mi_conexion
                mi_comando.CommandText = query
                mi_comando.CommandType = adCmdText
                mi_comando.Execute Registro
                
                    If Registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                    End If
            Else
            MsgBox "El registro ya existe, no se puede guardar", vbCritical, "Error al Guardar un Proceso"
            End If
        Else
            Set mi_comando = New ADODB.Command
            On Error Resume Next
            query = "Update TProcesos SET DesProceso = '" & Text2.Text & "' WHERE CveProceso = " & Text1 & ""
            mi_comando.ActiveConnection = mi_conexion
            mi_comando.CommandText = query
            mi_comando.CommandType = adCmdText
            mi_comando.Execute Registro
                
                If Registro > 0 Then
                    MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                End If
        End If
    End If
Set mi_recordset = New ADODB.Recordset

With mi_recordset
    .ActiveConnection = mi_conexion
    .CursorLocation = adUseClient
    .CursorType = adOpenStatic
    .LockType = adLockOptimistic
    .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
    .Open Options:=adCmdText
End With

mi_recordset.Find "CveProceso=" & Trim(Text1.Text) & ""
llenadatos
mi_recordset.Close
Text1.Enabled = False
Text2.Enabled = False
cmdAgregar.Caption = "&Agregar"
cmdModificar.Caption = "&Modificar"
cmdAgregar.Enabled = True
cmdModificar.Enabled = True
cmdEliminar.Enabled = True
cmdInforme.Enabled = True
cmdCerrar.Enabled = True
cmdControles(0).Enabled = True
cmdControles(1).Enabled = True
cmdControles(2).Enabled = True
cmdControles(3).Enabled = True
Check1.Enabled = True
End Sub

Private Sub cmdModificar_Click()
    If left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdAgregar.Enabled = False
        cmdEliminar.Enabled = False
        cmdBuscar.Enabled = False
        cmdInforme.Enabled = False
        cmdCerrar.Enabled = False
        Check1.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        Text1.Enabled = False
        Text2.Enabled = True
        Text2.SelLength = Len(Text2.Text)
        Text2.SetFocus
    Else
    cmdModificar.Caption = "&Modificar"
    Text1.Enabled = False
    Text2.Enabled = False
    cmdAgregar.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdInforme.Enabled = True
    cmdCerrar.Enabled = True
    Check1.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
    
        Set mi_recordset = New ADODB.Recordset
        
        With mi_recordset
            .ActiveConnection = mi_conexion
            .CursorLocation = adUseClient
            .CursorType = adOpenStatic
            .LockType = adLockOptimistic
            .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
            .Open Options:=adCmdText
        End With
        
        If mi_recordset.RecordCount > 0 Then
        llenadatos
        mi_recordset.Close
        End If
    End If
End Sub
    
Private Sub cmdEliminar_Click()
    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    
        Set mi_recordset = New ADODB.Recordset
        
        query = "DELETE FROM TProcesos WHERE CveProceso = " & Text1 & ""
        mi_recordset.ActiveConnection = mi_conexion
        mi_recordset.CursorLocation = adUseClient
        mi_recordset.CursorType = adOpenStatic
        mi_recordset.LockType = adLockReadOnly
        mi_recordset.Source = query
        mi_recordset.Open Options:=adCmdText
        
        Set mi_recordset = New ADODB.Recordset
        
        With mi_recordset
            .ActiveConnection = mi_conexion
            .CursorLocation = adUseClient
            .CursorType = adOpenStatic
            .LockType = adLockOptimistic
            .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
            .Open Options:=adCmdText
        End With
        
        If mi_recordset.RecordCount > 0 Then
        llenadatos
        mi_recordset.Close
        End If
    End If
End Sub

Private Sub cmdInforme_click()
MsgBox "Por el momento no hay ningún reporte disponible, vetrifique con su administrador", vbInformation + vbOKOnly
End Sub

Private Sub cmdCerrar_Click()
mi_conexion.Close
Unload Me
End Sub

Private Sub Check1_Click()
 'Definimos sus caracteristicas
    If Check1.Value = Checked Then
        Text3.Enabled = True
        Text3.SetFocus
        Option1.Enabled = True
        Option2.Enabled = True
        cmdBuscar.Enabled = True
        cmdAgregar.Enabled = False
        cmdGuardar.Enabled = False
        cmdModificar.Enabled = False
        cmdEliminar.Enabled = False
        cmdInforme.Enabled = False
        cmdCerrar.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
    Else
        Text3.Enabled = False
        Text3.Text = ""
        Option1.Enabled = False
        Option2.Enabled = False
        cmdBuscar.Enabled = False
        cmdAgregar.Enabled = True
        cmdGuardar.Enabled = True
        cmdModificar.Enabled = True
        cmdEliminar.Enabled = True
        cmdInforme.Enabled = True
        cmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
    End If
End Sub

Private Sub cmdControles_Click(Index As Integer)
    MoverRegistro (Index)
    If mi_recordset.RecordCount > 0 Then llenadatos
    mi_recordset.Close
End Sub

Public Sub MoverRegistro(ByVal button As Integer)
    Set mi_recordset = New ADODB.Recordset

    With mi_recordset
        .ActiveConnection = mi_conexion
        .CursorLocation = adUseClient
        .CursorType = adOpenStatic
        .LockType = adLockOptimistic
        .Source = "SELECT  CveProceso, DesProceso FROM TProcesos"
        .Open Options:=adCmdText
    End With

    mi_recordset.Find "CveProceso=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case button
    Case 0: mi_recordset.MoveFirst
    Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst
    Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast
    Case 3: mi_recordset.MoveLast
    End Select
End Sub

Private Sub Text1_keypress(KeyAscii As Integer)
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

Private Sub Check1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    ' Si se pulsa Intro, activar el check1
        Case vbKeyReturn
            Check1.Value = 1
    ' Cancelar si se pulsa ESC
        Case vbKeyEscape
            Check1.Value = 0
    End Select
End Sub

