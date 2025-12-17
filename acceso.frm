VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form ACCESO 
   BorderStyle     =   0  'None
   Caption         =   "ACCESO AL SISTEMA"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4905
   Icon            =   "acceso.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   4905
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAccesar 
      Caption         =   "Entrar"
      Height          =   840
      Left            =   3480
      TabIndex        =   12
      Top             =   4200
      Width           =   750
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00C0C0C0&
      ForeColor       =   &H00000000&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1620
      MaxLength       =   10
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   4740
      Width           =   1695
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00C0C0C0&
      Height          =   315
      ItemData        =   "acceso.frx":0A02
      Left            =   1620
      List            =   "acceso.frx":0A04
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   4200
      Width           =   1695
   End
   Begin VB.CommandButton cmdAccesar1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Entrar"
      Height          =   855
      Left            =   3480
      MouseIcon       =   "acceso.frx":0A06
      MousePointer    =   99  'Custom
      Picture         =   "acceso.frx":0B64
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4200
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "Cancelar"
      Height          =   315
      Left            =   3420
      MouseIcon       =   "acceso.frx":182E
      MousePointer    =   99  'Custom
      TabIndex        =   3
      Top             =   5280
      Width           =   855
   End
   Begin VB.Timer Timer2 
      Interval        =   1
      Left            =   960
      Top             =   3000
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   360
      TabIndex        =   4
      Text            =   "Contador"
      Top             =   3000
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   120
      Top             =   240
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "acceso.frx":198C
      Top             =   840
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Versión"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   3360
      TabIndex        =   11
      Top             =   6720
      Width           =   1395
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   570
      TabIndex        =   10
      Top             =   4260
      Width           =   975
   End
   Begin VB.Label lblClave 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "CONTRASEÑA:"
      BeginProperty Font 
         Name            =   "Century Gothic"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   60
      TabIndex        =   9
      Top             =   4800
      Width           =   1545
   End
   Begin VB.Label HoraActual 
      BackStyle       =   0  'Transparent
      Caption         =   "H"
      ForeColor       =   &H00000080&
      Height          =   195
      Left            =   1920
      TabIndex        =   8
      Top             =   5160
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      ForeColor       =   &H80000007&
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   2640
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label36 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "fecha"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   600
      TabIndex        =   6
      Top             =   60
      Visible         =   0   'False
      Width           =   3015
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      ForeColor       =   &H00000080&
      Height          =   195
      Left            =   1440
      TabIndex        =   5
      Top             =   5160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   7215
      Left            =   0
      Picture         =   "acceso.frx":1BC0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   4950
   End
End
Attribute VB_Name = "ACCESO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'********************************************************************************'
'**************************** PROGRAMA ACCESO *************************************'
'********************************************************************************'
'Descripción: Programa para poder accesar a la pantalla del menú con la clave y
'             password almacenados en la base de datos, de acuerdo al usuraio que
'             se desee utilizar.
'
'********************************************************************************'
'********************************************************************************'

'Esta version incluye la emisión de documentos fiscales digitales CFD (Facturas y Notas de crédito)
'Inicio del proyecto: 28 de julio de 2010 y se concluyó el 19 de noviembre de 2010

'Nota cuando se cambie la ubicaciòn de la base datos, buscar el adocontrol llamado "Quno", y cambiar la IP
'del servidor en su cadena de conexiòn

Option Explicit

Dim mi_conexion   As ADODB.Connection

Dim mi_recordset  As ADODB.Recordset

Dim mi_comando    As Command

Dim vsClaveActual As String

Dim vsClaveNueva  As String

Dim vsClaveNuevaC As String

Dim vbClaveNueva  As Boolean





    Private Sub combo1_Click()

    Dim mi_recordset As ADODB.Recordset

    Dim vsQuery      As String
    
    oUsuario.UsuarioId = Combo1.ItemData(Combo1.ListIndex)
    vsQuery = "Exec ConsultaDatosUsuario " & oUsuario.UsuarioId
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
    
    vsClaveActual = mi_recordset.Fields("Clave").value
    
    If Trim(mi_recordset.Fields("GrabarNuevaClave").value) = "N" Then
        lblClave.Caption = "Contraseña:"
        lblClave.ForeColor = vbBlack
        vbClaveNueva = False
    Else
        lblClave.Caption = "Nueva Clave:"
        lblClave.ForeColor = vbRed
        vbClaveNueva = True
    End If
    
    Text1.Text = ""
    
End Sub

Private Sub Form_Load()
    '*******************************************************************************************************
    'Para limitar la aplicación a una sola ejecución
    '
    '    If App.PrevInstance = True Then
    '      MsgBox "La Aplicación ya se esta ejecutando"
    '      End
    '    End If
    '
    '*******************************************************************************************************
    
    Set oUsuario = New CUsuario
    
    Usar_Local = False
    
    
    vCtlIntentos = 0
    Cad_Conexion_DB_Rpt = ""
    
    Do While VerificaRegistro = False
    Loop
    
    If Usar_Local Then
        MsgBox "SISTEMA CONECTADO A LA BASE DE DATOS DE DESARROLLO", Box_Error
    End If
    
    '*******************************************************************************************************
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer las propiedades iniciales a cada control
    
    Me.Caption = Trim("ACCESO AL SISTEMA")
    Text1.Text = ""
    Label36 = "La Fecha de Hoy es: " & Format(Date, "long Date")
    Label3.Caption = "Versión " & App.Major & "." & App.Minor & "." & App.Revision
    
    'Llenar Combo de Usuarios existentes.

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ComboUsuarios", mi_conexion, mi_recordset, False, False)
        
    While Not mi_recordset.EOF

        Me.Combo1.AddItem mi_recordset("Descripcion").value
        Me.Combo1.ItemData(Me.Combo1.NewIndex) = mi_recordset("CampoID").value
        mi_recordset.MoveNext

    Wend
    
    Me.Combo1.ListIndex = 0
    
    Aplicar_skin Me
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 6", mi_conexion, mi_recordset, False, False)
                       
    If Not mi_recordset.EOF Then
        If Trim(App.Major & "." & App.Minor & "." & App.Revision) <> Trim(mi_recordset.Fields("Valor")) Then

            
            MsgBox "El Sistema Altima requiere la Versión " & Trim(mi_recordset.Fields("Valor")) & Chr(10) & "Actualmente cuentas con  la " & Label3.Caption & Trim$(10) & " Favor de comunicarse al departamento de sistemas", vbOKOnly, "Actualización Automatica"
         
            
'
'            Dim ret As String
'            ret = Shell("rundll32.exe url.dll,FileProtocolHandler " & ("C:\UpdateAltima\Actualizador.lnk"))

            
           ' Shell ("C:\UpdateAltima\Actualizador.lnk")
            'Shell ("\\192.168.0.239\Publica\Sistemas\SistemaAltima\Setup\Uniformes Altima.exe")
            End

        End If
    End If

    With mi_recordset

        If .State = adStateOpen Then
            .Close
        End If

        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set ACCESO = Nothing
End Sub

Private Sub cmdAccesar_Click()

    Dim vsQuery    As String

    Dim vAsunto    As String

    Dim vMensaje   As String

    Dim mi_comando As Command

    Dim Error      As Boolean

    Dim registro   As Integer

    Dim xbandera   As Boolean

    Dim vfecha     As String

    Dim xCadena    As String
    
    If vbClaveNueva Then
        If Trim(Text1.Text) <> "" Then
            If vsClaveNueva = "" Then
                vsClaveNueva = Trim$(Text1.Text)
                Text1.Text = ""
                lblClave.Caption = "Confirma Clave:"
                Text1.SetFocus

                Exit Sub

            Else
                vsClaveNuevaC = Trim$(Text1.Text)

                If vsClaveNueva = vsClaveNuevaC Then
                    vsQuery = "Exec ActualizaClaveUsuario " & oUsuario.UsuarioId & ", '" & vsClaveNuevaC & "'"
                    Set mi_comando = New Command
                    Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, registro, False)

                    If registro > 0 Then
                        vbClaveNueva = False
                        MsgBox "Nueva Clave Guardada Exitosamenete", Box_Informacion, "Nueva Clave"
                    Else
                        MsgBox "Reintenta"
                        lblClave.Caption = "Nueva Clave:"
                        vsClaveNueva = ""
                        vsClaveNuevaC = ""
                    End If

                Else
                    MsgBox "No coinciden las claves, vuelve a intentarlo", vbOKOnly + vbExclamation
                    lblClave.Caption = "Nueva Clave:"
                    Me.Text1.Text = ""
                    vsClaveNueva = ""
                    vsClaveNuevaC = ""

                    Exit Sub

                End If
            End If

        Else
            MsgBox "Escribe una contraseña"
            Text1.SetFocus

            Exit Sub

        End If
    End If
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ExistenciaUsuario " & "'" & Combo1.Text & "','" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Usuario"
    Label4 = Label4
    
    If Not mi_recordset.EOF Then

        With oUsuario
            .UsuarioId = mi_recordset.Fields("UsuarioId")
            .Usuario = mi_recordset.Fields("Usuario")
            .EsAdministrador = IIf(mi_recordset.Fields("UsuarioId") = 1, True, False)
            .EsGerente = IIf(mi_recordset.Fields("EsGerente") = "S", True, False)
            .NombreUsuario = mi_recordset.Fields("NombreUsuario")
            .EditarPedCerradoPorExp = IIf(mi_recordset.Fields("EditarPedidoExp") = "S", True, False)
            .Clave = mi_recordset.Fields("Clave")
            .DepartamentoId = mi_recordset.Fields("DepartamentoId")
        End With

    End If
    
    If mi_recordset.BOF Then
        Text2.Text = Val(Text2.Text) + 1
        MsgBox " Clave de Acceso Incorrecta", vbCritical
        Text1.Text = ""
        Text1.SetFocus

        If Val(Text2.Text) = 3 Then
            MsgBox " VERIFICA TU CLAVE DE ACCESO ", vbExclamation, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            mi_conexion.Close
            Set mi_conexion = Nothing
            Unload Me
        End If

    Else
        Combo1.Enabled = False
        Text1.Enabled = False
        cmdAccesar.Enabled = False
        cmdExit.Enabled = False
'
        If Not Usar_Local Then
        

            '*******************************************************************************************************************************
            'Envia por E-mail los pedidos a los agentes de ventas

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute VerificarEnvioEmail1 " & "1", mi_conexion, mi_recordset, False, False)

            If mi_recordset.EOF Then
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then
                    vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                Else
                    vfecha = Format("dd/mm/yyyy hh:mm:ss")
                End If

                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute PedidosTelasFaltantes", mi_conexion, mi_recordset, False, False)

                xCadena = ""
                xbandera = False

                Do While Not mi_recordset.EOF

                    If Len(Trim(mi_recordset.Fields("EmailAgente"))) > 0 Then
                        xbandera = True
                        xCadena = xCadena & mi_recordset.Fields("IdsPedxMod") + ", "
                        vAsunto = "Cambio de tela urgente del pedido " & Trim(mi_recordset.Fields("NoPedido"))
                        vMensaje = "Para: " & Trim(mi_recordset.Fields("NombreAgente")) & Chr(10) & Chr(10) & "Cuentas con 3 días para hacer el cambio de tela(s) " & Trim(mi_recordset.Fields("CveTela")) & " y NO se vea afectada la fecha de entrega ( " & Trim(mi_recordset.Fields("FechaEntrega")) & " ) de tu pedido " & Trim(mi_recordset.Fields("NoPedido")) & Chr(10) & Chr(10) & "Fecha y hora de envío: " & vfecha

                        'EnviarEmail "sistemas@uniformes-altima.com.mx", "SISTEMAS", "sistemas@uniformes-altima.com.mx", "; dar9k9@hotmail.com", vAsunto, vMensaje, ""
                        EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", Trim(mi_recordset.Fields("EmailAgente")), "adangomez@uniformes-altima.com.mx; gcia.prod@uniformes-altima.com.mx", vAsunto, vMensaje, ""
                    End If

                    mi_recordset.MoveNext
                Loop

                If xbandera Then
                    If Len(xCadena) > 0 Then
                        xCadena = Left(xCadena, Len(xCadena) - 2)
                    End If

                    '******************************************************************************************************

                    xQuery = "Execute ActualizaEstatusEnvioEmailPedxMod "
                    xQuery = xQuery & "'" & xCadena & "'"

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

                    '******************************************************************************************************

                    xQuery = "Execute AgregarEnvioNotificacion "
                    xQuery = xQuery & "" & 1 & ""

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                End If
            End If

        End If

        If Not Usar_Local Then

            '*******************************************************************************************************************************
            'Envia por E-mail prendas faltantes con ruta 2

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute VerificarEnvioEmail1 " & "2", mi_conexion, mi_recordset, False, False)

            If mi_recordset.EOF Then
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then
                    vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                Else
                    vfecha = Format("dd/mm/yyyy hh:mm:ss")
                End If

                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute PedidosPrendasFaltantes", mi_conexion, mi_recordset, False, False)

                xCadena = ""
                xbandera = False

                Do While Not mi_recordset.EOF

                    If Len(Trim(mi_recordset.Fields("EmailAgente"))) > 0 Then
                        xbandera = True
                        xCadena = xCadena & mi_recordset.Fields("IdsPedxMod") + ", "
                        vAsunto = "Prendas Pendientes de Fabricante PEDIDO " & Trim(mi_recordset.Fields("NoPedido"))
                        vMensaje = "El modelo " & Trim(mi_recordset.Fields("Modelo")) & " con la Clave de Tela ( " & Trim(mi_recordset.Fields("CveTela")) & " ) del Pedido " & Trim(mi_recordset.Fields("NoPedido")) & " con Fecha de entrega  ( " & Trim(mi_recordset.Fields("FechaEntrega")) & " ) no ha sido recibidos en el A.P.T." & Chr(10) & Chr(10) & "Favor de agilizar con el fabricante la entrega de estas prendas" & Chr(10) & Chr(10) & "Fecha y hora de envío: " & vfecha

                        EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", "gcia.prod@uniformes-altima.com.mx", "jefe.maq@uniformes-altima.com.mx; almacenpt@uniformes-altima.com.mx", vAsunto, vMensaje, ""

                        'EnviarEmail "sistemas@uniformes-altima.com.mx", "SISTEMAS", "sistemas@uniformes-altima.com.mx", "; dar9k9@hotmail.com", vAsunto, vMensaje, ""

                    End If

                    mi_recordset.MoveNext
                Loop

                If xbandera Then
                    If Len(xCadena) > 0 Then
                        xCadena = Left(xCadena, Len(xCadena) - 2)
                    End If

                    '******************************************************************************************************

                    xQuery = "Execute ActualizaEstatusEnvioEmailPedxMod "
                    xQuery = xQuery & "'" & xCadena & "'"

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    '
                    '******************************************************************************************************

                    xQuery = "Execute AgregarEnvioNotificacion "
                    xQuery = xQuery & "" & 2 & ""

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                End If
            End If
        End If

        '
        If Not Usar_Local Then
            '*******************************************************************************************************************************
            'Envia por E-mail prendas faltantes con ruta 4

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute VerificarEnvioEmail1 " & "3", mi_conexion, mi_recordset, False, False)

            If mi_recordset.EOF Then
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then
                    vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                Else
                    vfecha = Format("dd/mm/yyyy hh:mm:ss")
                End If

                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute PedidosPrendasFaltantesR4", mi_conexion, mi_recordset, False, False)

                xCadena = ""
                xbandera = False

                Do While Not mi_recordset.EOF

                    If Len(Trim(mi_recordset.Fields("EmailAgente"))) > 0 Then
                        xbandera = True
                        xCadena = xCadena & mi_recordset.Fields("IdsPedxMod") + ", "
                        vAsunto = "Prendas Faltantes de proveedor PEDIDO " & Trim(mi_recordset.Fields("NoPedido"))
                        vMensaje = "El modelo " & Trim(mi_recordset.Fields("Modelo")) & " con la Clave de Tela ( " & Trim(mi_recordset.Fields("CveTela")) & " ) del Pedido " & Trim(mi_recordset.Fields("NoPedido")) & " con Fecha de entrega  ( " & Trim(mi_recordset.Fields("FechaEntrega")) & " ) no ha sido recibidos en el A.P.T." & Chr(10) & Chr(10) & "Favor de agilizar con el proveedor la entrega de estas prendas" & Chr(10) & Chr(10) & "Fecha y hora de envío: " & vfecha

                        EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", "gcia.prod@uniformes-altima.com.mx", "almacenpt@uniformes-altima.com.mx; compras_1@uniformes-altima.com.mx", vAsunto, vMensaje, ""

                        'EnviarEmail "sistemas@uniformes-altima.com.mx", "SISTEMAS", "sistemas@uniformes-altima.com.mx", "; dar9k9@hotmail.com", vAsunto, vMensaje, ""
                    End If

                    mi_recordset.MoveNext
                Loop

                If xbandera Then
                    If Len(xCadena) > 0 Then
                        xCadena = Left(xCadena, Len(xCadena) - 2)
                    End If

                    '******************************************************************************************************

                    xQuery = "Execute ActualizaEstatusEnvioEmailPedxMod "
                    xQuery = xQuery & "'" & xCadena & "'"

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

                    '******************************************************************************************************

                    xQuery = "Execute AgregarEnvioNotificacion "
                    xQuery = xQuery & "" & 3 & ""

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                End If
            End If

        End If



'        *******************************************************************************************************************************

        Dim fsplash
        
        Set fsplash = New SPLASH
        fsplash.Show

        While fsplash.Visible: DoEvents: Wend

        Unload fsplash
        Set fsplash = Nothing
        
        Dim fMenu As MENU

        Set fMenu = New MENU
        Call MENU.Cargar(oUsuario.Usuario)
        Set fMenu = Nothing
        Unload Me
    End If

End Sub

Private Sub cmdExit_Click()
    Set oUsuario = Nothing 'Quita el objeto de la memoria
    Unload Me
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    
    If KeyAscii = 13 Then
        cmdAccesar_Click
    End If

End Sub

Private Sub Timer1_Timer()

    If Me.Caption = "" Then
        Me.Caption = "ACCESO AL SISTEMA"
    Else
        Me.Caption = ""
    End If

End Sub

Private Sub Timer2_Timer()
    HoraActual = Time
End Sub
