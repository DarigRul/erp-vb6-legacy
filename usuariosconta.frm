VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form USUACONTA 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Usuarios de Contabilidad"
   ClientHeight    =   3735
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5280
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3735
   ScaleWidth      =   5280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "usuariosconta.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "usuariosconta.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Agregar un Registro"
      Top             =   1200
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "usuariosconta.frx":07A4
      MousePointer    =   99  'Custom
      Picture         =   "usuariosconta.frx":0AAE
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Guardar un Registro"
      Top             =   2160
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   1200
      MouseIcon       =   "usuariosconta.frx":0F75
      MousePointer    =   99  'Custom
      Picture         =   "usuariosconta.frx":127F
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar un Registro"
      Top             =   1200
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   1200
      MouseIcon       =   "usuariosconta.frx":17C2
      MousePointer    =   99  'Custom
      Picture         =   "usuariosconta.frx":1ACC
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Eliminar un Registro"
      Top             =   2160
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   3000
      MouseIcon       =   "usuariosconta.frx":1F38
      MousePointer    =   99  'Custom
      Picture         =   "usuariosconta.frx":2242
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Salir de la Ventana"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   3360
      TabIndex        =   1
      Top             =   1200
      Width           =   1815
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   3360
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   1680
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   480
      Picture         =   "usuariosconta.frx":254C
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   7
      Top             =   1320
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   1320
      Picture         =   "usuariosconta.frx":29E6
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   13
      Top             =   1320
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "usuariosconta.frx":2F29
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   12
      Top             =   2280
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "usuariosconta.frx":3233
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   14
      Top             =   3465
      Width           =   5280
      _ExtentX        =   9313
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
            Object.Width           =   4128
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
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   120
      Picture         =   "usuariosconta.frx":3467
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2265
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   480
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2280
      TabIndex        =   9
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2160
      TabIndex        =   8
      Top             =   1680
      Width           =   1215
   End
End
Attribute VB_Name = "USUACONTA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************** PROGRAMA USUARIOS CONTABILIDAD ****************************'
'********************************************************************************'
'Descripción: Programa que sirve para dar de alta, consultar, modificar a usuarios
'             en el cual se le asignan permisos para las opciones de los menus que
'             que se le deseen dar.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim mi_comando   As Command

'ist151009 Dim mi_conexion As Connection
'ist151009 Dim mi_recordset As Recordset
'ist151009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist151009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist151009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establece las propiedades iniciales de cada Control
    Text1.Text = ""
    Text2.Text = ""
    Text1.MaxLength = 30
    Text2.MaxLength = 6
    Text2.Enabled = False
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set USUACONTA = Nothing
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim i As Integer
        
        'Consulta para traer al Usuario de la BD
        Set mi_recordset = New ADODB.Recordset
    
        'ist151009
        '        Query = "SELECT IdUsuario" & _
        '        " FROM TUsuario" & _
        '        " WHERE IdUsuario ='" & Text1.Text & "'"
        '
        '        mi_recordset.ActiveConnection = mi_conexion
        '        mi_recordset.CursorLocation = adUseClient
        '        mi_recordset.CursorType = adOpenForwardOnly
        '        mi_recordset.LockType = adLockReadOnly
        '        mi_recordset.Source = Query
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta370 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
        Set Label3.DataSource = mi_recordset
        Label3.DataField = "Usuario"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Text1.Text = "" Then
            MsgBox "Introduce el nombre de un usuario", vbExclamation + vbOKOnly
            Text1.SetFocus
        Else

            'Si el usuario no existe
            If Label3 = "" Then

                'Contraseña para poder ingresar un usuario nuevo
                Dim Borra As String

                Do
                    Borra = Trim(UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  agregar.", Space(22) & "¡Uniformes Altima ! ")))

                    If Borra <> "ADDUSUA" Then
                        MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                    End If

                Loop Until Trim(Borra) = "" Or Trim(Borra) = "ADDUSUA"
                     
                If Trim(Borra) = "" Then
                    MsgBox "Se ha cancelado la acción para agregar.", vbExclamation, "Uniformes Altima"
                ElseIf Trim(Borra) = "ADDUSUA" Then
                    
                    'Cambiar el nombre al Botón
                    cmdAgregar.Caption = "Cancelar"
                    cmdAgregar.Picture = Picture3.Picture
                    cmdAgregar.ToolTipText = "Cancelar"
                    'Cambiar las propiedades de los controles
                    Text1.Enabled = False
                    Text2.Enabled = True
                    Text2.SetFocus
                    cmdBuscar.Enabled = False
                    cmdGuardar.Enabled = True
                    cmdEliminar.Enabled = False
                    cmdCerrar.Enabled = False
                End If

            Else
                'El usuario ya existe
                MsgBox "El nombre de usuario que escribio ya esta dado de alta, por favor escriba otro nombre de usuario que no exista.", vbCritical + vbOKOnly
                Text1.Text = ""
                Text1.SetFocus
            End If
        End If
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text1.Text = ""
        Text2.Text = ""
        Text1.Enabled = True
        Text2.Enabled = False
        cmdBuscar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = False
        cmdCerrar.Enabled = True
        Text1.SetFocus
    End If

End Sub

Private Sub cmdGuardar_Click()

    If Text1.Text = "" Then
        MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
        Text1.SetFocus
    Else

        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
    
            'Consulta para saber si el usuario ya existe
            Set mi_recordset = New ADODB.Recordset
        
            'ist151009
            '            Query = "SELECT IdUsuario" & _
            '            " FROM TUsuario" & _
            '            " WHERE IdUsuario ='" & Text1.Text & "'"
            '
            '            mi_recordset.ActiveConnection = mi_conexion
            '            mi_recordset.CursorLocation = adUseClient
            '            mi_recordset.CursorType = adOpenStatic
            '            mi_recordset.LockType = adLockOptimistic
            '            mi_recordset.Source = Query
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta371 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
            Set Label5.DataSource = mi_recordset
            Label5.DataField = "Usuario"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si el usuario ya existe
            If Label5 <> "" Then
                MsgBox ("El usuario ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
            Else

                'El usuario no existe
                If Text2.Text = "" Then
                    MsgBox "Introduce tu contraseña", vbInformation + vbOKOnly

                    Exit Sub
                
                Else
                    'Comando que inserta un regsitro
                    Set mi_comando = New ADODB.Command
                    'On Error Resume Next
                    '                query = "INSERT INTO TUsuario(IdUsuario, IdPassword)" & _
                    '                " VALUES('" & Text1.Text & "','" & Text1.Text & "');"
    
                    'ist151009
                    '                    Query = "INSERT INTO TUsuario (IdUsuario, IdPassword)" & _
                    '                    " VALUES('" & Text1.Text & "','" & Text2.Text & "')"
                    
                    Query = "Execute Agregar61 "
                    Query = Query & "'" & Text1.Text & "',"
                    Query = Query & "'" & Text2.Text & "'"
                    
                    '                    mi_comando.ActiveConnection = mi_conexion
                    '                    mi_comando.CommandText = Query
                    '                    mi_comando.CommandType = adCmdText
                    '                    mi_comando.Execute registro
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                    If registro > 0 Then
                        MsgBox "El Usuario ha sido agregado", vbInformation + vbOKOnly
                        cmdAgregar.Caption = "&Agregar"
                        cmdAgregar.Picture = Picture1.Picture
                        cmdAgregar.ToolTipText = "Agregar un Registro"
                        Text1.Text = ""
                        Text2.Text = ""
                        Text1.Enabled = True
                        Text2.Enabled = False
                        cmdBuscar.Enabled = True
                        cmdGuardar.Enabled = False
                        cmdEliminar.Enabled = False
                        cmdCerrar.Enabled = True
                        Text1.SetFocus
                    End If
                End If
            End If

        Else

            If Text2.Text = "" Then
                MsgBox "Introduce tu contraseña", vbInformation + vbOKOnly

                Exit Sub

            Else

                'Contraseña de acceso para poder modificar un Usuario
                Dim Borra As String

                Do
                    Borra = InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  modificar.", Space(22) & "¡Uniformes Altima ! ")

                    If Borra <> "UPTUSUA" Then
                        MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                    End If

                Loop Until Trim(Borra) = "" Or Trim(Borra) = "UPTUSUA"
                     
                If Trim(Borra) = "" Then
                    MsgBox "Se ha cancelado la acción para modificar.", vbExclamation, "Uniformes Altima"
                ElseIf Trim(Borra) = "UPTUSUA" Then
                    
                    'Comando que actualiza un registro
                    Set mi_comando = New ADODB.Command
                    'On Error Resume Next
                    
                    'ist151009
                    '                    Query = "Update TUsuario" & _
                    '                    " SET IdPassword='" & Text2.Text & "'" & _
                    '                    " WHERE IdUsuario ='" & Text1.Text & "'"
                    
                    Query = "Execute Actualizar61 "
                    Query = Query & "'" & Text1.Text & "',"
                    Query = Query & "'" & Text2.Text & "'"
                    
                    '                    mi_comando.ActiveConnection = mi_conexion
                    '                    mi_comando.CommandText = Query
                    '                    mi_comando.CommandType = adCmdText
                    '                    mi_comando.Execute registro
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                    If registro > 0 Then
                        MsgBox "El Usuario ha sido modificado", vbInformation + vbOKOnly
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        Text1.Text = ""
                        Text2.Text = ""
                        Text1.Enabled = True
                        Text2.Enabled = False
                        cmdBuscar.Enabled = True
                        cmdAgregar.Enabled = True
                        cmdGuardar.Enabled = False
                        cmdEliminar.Enabled = False
                        cmdCerrar.Enabled = True
                        Text1.SetFocus
                    End If
                End If
            End If
        End If
    End If

End Sub

Private Sub cmdBuscar_Click()
        
    If Text1.Text = "" Then
        MsgBox "Introduce un usuario a buscar", vbExclamation + vbOKOnly
        Text1.SetFocus
    Else

        If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
            'Consulta para buscar el usuario y sus accesos
            Set mi_recordset = New ADODB.Recordset
                
            'ist151009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT IdPassword" & _
            '                  " FROM TUsuario" & _
            '                  " WHERE IdUsuario='" & Text1.Text & "'"
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta372 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
            
            'Si no hay registros relacionados
            If mi_recordset.BOF Then
                MsgBox "El usuario: " & Text1.Text & " que busca no existe", vbCritical, "Error al buscar el usuario"
                Text1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'Si hay datos
                'Cambiar las propiedades de los controles
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                Text1.Enabled = False
                Text2.Enabled = True
                cmdAgregar.Enabled = False
                cmdGuardar.Enabled = True
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = False
              
                'llenar los datos en cada control correspondiente
                'On Error Resume Next
                Text2.Text = mi_recordset("Clave").value
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            'Se cambia de nombre este botón y la imagen
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            Text1.Text = ""
            Text2.Text = ""
            Text1.Enabled = True
            Text2.Enabled = False
            cmdAgregar.Enabled = True
            cmdGuardar.Enabled = False
            cmdEliminar.Enabled = False
            cmdCerrar.Enabled = True
            Text1.SetFocus
        End If
    End If

End Sub

Private Sub cmdEliminar_Click()
        
    If Text1.Text = "" Or cmdAgregar.Enabled = True Then
        MsgBox "Verifique que exista el Usuario", vbExclamation, "Aviso"
    Else

        If MsgBox("¿Esta seguro que desea eliminar el usuario?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

            'Contraseña de acceso para poder eliminar un Usuario
            Dim Borra As String

            Do
                Borra = InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  eliminar.", Space(22) & "¡Uniformes Altima ! ")

                If Borra <> "DELUSUA" Then
                    MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                End If

            Loop Until Trim(Borra) = "" Or Trim(Borra) = "DELUSUA"
                 
            If Trim(Borra) = "" Then
                MsgBox "Se ha cancelado la acción para eliminar.", vbExclamation, "Uniformes Altima"
            ElseIf Trim(Borra) = "DELUSUA" Then
                
                'Comando que elimina un regsitro
                On Error Resume Next
                
                'ist151009
                '                Query = "DELETE FROM TUsuario" & _
                '                " WHERE IdUsuario = '" & Text1.Text & "'"
                
                Query = "Execute Eliminar34 '" & Text1.Text & "'"
                
                '                mi_conexion.Execute Query, , adCmdText
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                Text1.Text = ""
                Text2.Text = ""
                Text1.Enabled = True
                Text2.Enabled = False
                cmdBuscar.Enabled = True
                cmdAgregar.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
                Text1.SetFocus
            End If
        End If
    End If

End Sub

Private Sub Image1_Click()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyF12 And Shift = 1 Then
        If Text2.SelLength = Len(Text2.Text) Then
            Text2.PasswordChar = ""
        Else
            Text2.PasswordChar = "*"
        End If

    Else
        Text2.PasswordChar = "*"
    End If

End Sub

