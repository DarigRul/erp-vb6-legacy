VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Procesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents EventError As clsError
Attribute EventError.VB_VarHelpID = -1

Public Sub conecta(ByRef vsconecction As ADODB.Connection, _
                   ByRef HayError As Boolean, _
                   Optional ByRef Cad_Conexion_DB_Rpt As String = "")

    Dim vServidorPruebas As String

    Dim vBasePruebas     As String

    Dim vUsuario         As String

    Dim vClave           As String

ReIntenta:

    On Error GoTo ErrLoad
    
    vServidorPruebas = "192.168.0.241\ALTIMA_DEVELOPER"
    'vServidorPruebas = ".\Altima"
    
    vBasePruebas = "Altima"
    'vBasePruebas = "AltimaPruebas"
    
    vUsuario = "sa"
    vClave = "16x3270."
    
    Set vsconecction = New ADODB.Connection
    
    If Usar_Local Then
        'MsgBox "SERVIDOR LOCAL: ESTA BASE ES DE PRUEBAS. NO CAPTURE INFORMACION", Box_Error
        'ist231009 - Crea el DSN de sistema para vincular los reportes de access con SQL Server
    
        If utiliza_DSN(1, "SQL Server", vServidorPruebas, "Para vincular los reportes de access con SQL Server", "DsnAltima", vBasePruebas) Then

        End If
        
        'Cad_Conexion_DB = "Provider=SQLOLEDB.1;Data Source=" & vServidorPruebas & ";Network Library=DBMSSOCN;Initial Catalog=" & vBasePruebas & ";User ID=" & vUsuario & ";Password=" & vClave & ";"
        Cad_Conexion_DB = "Provider=SQLOLEDB.1;Data Source=" & vServidorPruebas & ";Persist Security Info=True;Initial Catalog=" & vBasePruebas & ";User ID=" & vUsuario & ";Password=" & vClave & ";"
        Cad_Conexion_DB_Depuracion = "Provider=SQLOLEDB.1;Data Source=" & vServidorPruebas & ";Persist Security Info=True;Initial Catalog=AltimaDepuradoPruebas;User ID=" & vUsuario & ";Password=" & vClave & ";"
        
        Path_BD_Reportes = "D:\Desarrollo\Sistema Altima\base de reportes\REPORTES.mdb"
        'Path_BD_Reportes = App.path & "\REPORTES.mdb"
        
        'Cad_imagenes = "D:\Desarrollo\Sistema Altima\Base de pruebas\Colección\"
        Cad_imagenes = "\\192.168.0.242\BASE\Colección\"
    Else
      
        Call TraeDatosdeRegistro
      
        If utiliza_DSN(1, "SQL Server", vCtlServidor, "Para vincular los reportes de access con SQL Server", "DsnAltima", vCtlBase) Then
      
        End If
      
        Cad_Conexion_DB = "Provider=SQLOLEDB.1;Data Source=" & vCtlServidor & ";Persist Security Info=True;Initial Catalog=" & vCtlBase & ";User ID=" & vCtlUsuario & ";Password=" & vCtlPassword & ";"
        Path_BD_Reportes = vCtlAccess
        Cad_Conexion_DB_Depuracion = "Provider=SQLOLEDB.1;Data Source=" & vCtlServidor & ";Persist Security Info=True;Initial Catalog=" & vCtlBase & ";User ID=" & vCtlUsuario & ";Password=" & vCtlPassword & ";"
        Cad_imagenes = vCtlImagenes
    
    End If
    
    With vsconecction
        .CursorLocation = adUseClient

        If Cad_Conexion_DB_Rpt = "" Then
            .ConnectionString = Cad_Conexion_DB
        Else
            .ConnectionString = Cad_Conexion_DB_Rpt
        End If

        .Properties("prompt") = 4
        .ConnectionTimeout = 30
        .Open
    End With

ErrLoad:

    If Err.Number <> 0 Then
        vCtlIntentos = vCtlIntentos + 1

        If vCtlIntentos > 1 Then End
        
        ErrorForm Err.Number
               
        HayError = True
        frmRegistro.Show 1

        Resume ReIntenta

    Else
        HayError = False
    End If

End Sub

Public Sub Consulta(ByVal Query As String, _
                    ByRef mi_conexion As ADODB.Connection, _
                    ByRef rst As ADODB.Recordset, _
                    ByRef HayError As Boolean, _
                    Optional AbrirEstatico As Boolean = True)

    On Error GoTo ErrLoad
    
Reconectar:
    
    Set rst = New ADODB.Recordset

    With rst

        If .State = adStateOpen Then
            .Close
        End If

        .CursorLocation = adUseClient

        If AbrirEstatico Then
            .Open Query, mi_conexion, adOpenStatic, adLockOptimistic, adCmdText
        Else
            .Open Query, mi_conexion, adOpenDynamic, adLockOptimistic, adCmdText
        End If

    End With
    
    HayError = False
    
    Exit Sub

ErrLoad:

    If Err.Number = -2147467259 Then
        Call Reestablece_conexion(mi_conexion)

        Resume Reconectar

        HayError = False
    ElseIf Err.Number <> 0 Then
        ErrorForm Err.Number
        HayError = True
    Else
        HayError = False
    End If

End Sub

Public Sub InsertarDatos(ByVal Query As String, _
                         ByRef mi_conexion As ADODB.Connection, _
                         ByRef mi_comando As ADODB.Command, _
                         ByRef registro As Integer, _
                         ByRef HayError As Boolean)

    On Error GoTo ErrLoad
    
Reconectar:

    Set mi_comando = New ADODB.Command
    
    Dim Proceso_Recordset As ADODB.Recordset

    Set Proceso_Recordset = New ADODB.Recordset

    Call usersesion.Consulta(Query, mi_conexion, Proceso_Recordset, HayError, False)

    If Not Proceso_Recordset.EOF Then
        registro = Proceso_Recordset.Fields("Ret")
    Else
        registro = 0
    End If

    Proceso_Recordset.Close
    Set Proceso_Recordset = Nothing

    HayError = False
    
    Exit Sub

ErrLoad:

    If Err.Number = -2147467259 Then
        Call Reestablece_conexion(mi_conexion)

        Resume Reconectar

        HayError = False
    ElseIf Err.Number <> 0 Then
        ErrorForm Err.Number
        HayError = True
    Else
        HayError = False
    End If

End Sub

Public Sub ActualizarDatos(ByVal Query As String, _
                           ByRef mi_conexion As ADODB.Connection, _
                           ByRef mi_comando As ADODB.Command, _
                           ByRef registro As Integer, _
                           ByRef HayError As Boolean)

    On Error GoTo ErrLoad
    
Reconectar:
    
    Set mi_comando = New ADODB.Command
    
    Dim Proceso_Recordset As ADODB.Recordset

    Set Proceso_Recordset = New ADODB.Recordset

    Call usersesion.Consulta(Query, mi_conexion, Proceso_Recordset, HayError, False)

    If Not Proceso_Recordset.EOF Then
        registro = Proceso_Recordset.Fields("Ret")
    Else
        registro = 0
    End If

    Proceso_Recordset.Close
    Set Proceso_Recordset = Nothing
    
    HayError = False
    
    Exit Sub

ErrLoad:

    If Err.Number = -2147467259 Then
        Call Reestablece_conexion(mi_conexion)

        Resume Reconectar

        HayError = False
    ElseIf Err.Number <> 0 Then
        ErrorForm Err.Number
        HayError = True
    Else
        HayError = False
    End If

End Sub

Public Sub EliminarDatos(ByVal Query As String, _
                         ByRef mi_conexion As ADODB.Connection, _
                         ByRef mi_comando As ADODB.Command, _
                         ByRef registro As Integer, _
                         ByRef HayError As Boolean)

    On Error GoTo ErrLoad
    
Reconectar:

    Set mi_comando = New ADODB.Command
    
    Dim Proceso_Recordset As ADODB.Recordset

    Set Proceso_Recordset = New ADODB.Recordset

    Call usersesion.Consulta(Query, mi_conexion, Proceso_Recordset, HayError, False)

    If Not Proceso_Recordset.EOF Then
        registro = Proceso_Recordset.Fields("Ret")
    Else
        registro = 0
    End If

    Proceso_Recordset.Close
    Set Proceso_Recordset = Nothing
    
    HayError = False
    
    Exit Sub

ErrLoad:

    If Err.Number = -2147467259 Then
        Call Reestablece_conexion(mi_conexion)

        Resume Reconectar

        HayError = False
    ElseIf Err.Number <> 0 Then
        ErrorForm Err.Number
        HayError = True
    Else
        HayError = False
    End If

End Sub

Private Sub Reestablece_conexion(ByRef mi_conexion_actual As ADODB.Connection)

    If mi_conexion_actual.State = 1 Then

        Dim xcadtemporal As String

        xcadtemporal = mi_conexion_actual.ConnectionString

        mi_conexion_actual.Close
        Set mi_conexion_actual = Nothing
        
        Dim mi_conexion_temporal As New ADODB.Connection

        mi_conexion_temporal.CursorLocation = adUseClient
        mi_conexion_temporal.ConnectionString = xcadtemporal
        mi_conexion_temporal.Properties("prompt") = 4
        mi_conexion_temporal.ConnectionTimeout = 30
        mi_conexion_temporal.Open
        Set mi_conexion_actual = mi_conexion_temporal
    End If

End Sub

Private Sub ErrorForm(ByVal lErrNumber As Long)
    Set EventError = New clsError
    Call EventError.SetError(lErrNumber)
    Set EventError = Nothing
End Sub

Private Sub EventError_Error(ByVal sTitle As String, _
                             ByVal sErr As String, _
                             ByVal sDescription As String)
    MsgBox sDescription, vbOKOnly + vbExclamation, sTitle
End Sub

