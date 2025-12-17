VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_MATERIALES 
   Caption         =   "Catalogo de Materiales"
   ClientHeight    =   8565
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmmateriales.frx":0000
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Picture         =   "frmmateriales.frx":08CA
   ScaleHeight     =   8565
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CheckBox chk1 
      Alignment       =   1  'Right Justify
      Caption         =   "¿ Considerar Para Piezas a Contar ?"
      Height          =   315
      Left            =   1560
      TabIndex        =   34
      Top             =   5160
      Width           =   2955
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   3360
      TabIndex        =   33
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3360
      TabIndex        =   20
      Top             =   2160
      Width           =   2895
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6360
      TabIndex        =   19
      Top             =   2760
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3360
      TabIndex        =   18
      Top             =   3360
      Width           =   2295
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   5760
      TabIndex        =   17
      Top             =   3960
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text6 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3360
      TabIndex        =   16
      Top             =   4560
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Pieza"
      Height          =   255
      Left            =   3360
      TabIndex        =   15
      Top             =   2760
      Width           =   735
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Metro"
      Height          =   255
      Left            =   4440
      TabIndex        =   14
      Top             =   2760
      Width           =   735
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Par"
      Height          =   255
      Left            =   5520
      TabIndex        =   13
      Top             =   2760
      Width           =   735
   End
   Begin VB.ComboBox cboProceso 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   3360
      TabIndex        =   12
      Top             =   3960
      Width           =   2295
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   5520
      MouseIcon       =   "frmmateriales.frx":17153
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1745D
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   6000
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   4800
      MouseIcon       =   "frmmateriales.frx":1789F
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":17BA9
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   6000
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   3360
      MouseIcon       =   "frmmateriales.frx":17FEB
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":182F5
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   6000
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   4080
      MouseIcon       =   "frmmateriales.frx":18737
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":18A41
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   6000
      Width           =   615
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
      MouseIcon       =   "frmmateriales.frx":18E83
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1918D
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   1680
      MouseIcon       =   "frmmateriales.frx":19497
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":197A1
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmmateriales.frx":19C36
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":19F40
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Modificar un Registro"
      Top             =   3840
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmmateriales.frx":1A396
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1A6A0
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Agregar un Registro"
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmmateriales.frx":1AB3A
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1AE44
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Guardar un Registro"
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   480
      MouseIcon       =   "frmmateriales.frx":1B30B
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1B615
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   2880
      MouseIcon       =   "frmmateriales.frx":1BA81
      MousePointer    =   99  'Custom
      Picture         =   "frmmateriales.frx":1BD8B
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir de la Ventana"
      Top             =   7080
      Width           =   855
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   600
      Picture         =   "frmmateriales.frx":1C095
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   0
      Top             =   3960
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmmateriales.frx":1C4EB
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   23
      Top             =   8295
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
            TextSave        =   "04:30 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   720
      Picture         =   "frmmateriales.frx":1C71F
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   22
      Top             =   1560
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   600
      Picture         =   "frmmateriales.frx":1CBB9
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   21
      Top             =   2760
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label Label100 
      Caption         =   "Label100"
      Height          =   255
      Left            =   3960
      TabIndex        =   32
      Top             =   480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. de Material:"
      Height          =   255
      Left            =   1560
      TabIndex        =   31
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      Height          =   255
      Left            =   1560
      TabIndex        =   30
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad de Medida:"
      Height          =   255
      Left            =   1560
      TabIndex        =   29
      Top             =   2760
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo:"
      Height          =   255
      Left            =   1560
      TabIndex        =   28
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
      Height          =   255
      Left            =   1560
      TabIndex        =   27
      Top             =   3960
      Width           =   1575
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Unitario:"
      Height          =   255
      Index           =   0
      Left            =   1560
      TabIndex        =   26
      Top             =   4560
      Width           =   1575
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      Height          =   255
      Left            =   6240
      TabIndex        =   25
      Top             =   3960
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   6840
      TabIndex        =   24
      Top             =   3960
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   360
      Picture         =   "frmmateriales.frx":1CEC3
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   360
      Picture         =   "frmmateriales.frx":1D976
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
End
Attribute VB_Name = "CATALOGO_DE_MATERIALES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************* PROGRAMA CATALOGO DE MATERIALES ****************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un material de la
'             de la Base de datos en la tabla TMateriales.
'
'Observaciones: No se podra eliminar el material seleccionado si tiene registros
'               relacionados con la tabla de TPrendas
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando                As Command

Dim mi_conexion               As ADODB.Connection

Dim mi_recordset              As ADODB.Recordset

Dim mi_parametro              As ADODB.Parameter

Dim Query                     As String

Dim MAXIMO                    As Integer

Private NameConecction        As String

Private WithEvents EventError As clsError
Attribute EventError.VB_VarHelpID = -1

Public usersesion             As New Procesos

Dim ConsultaCriterio          As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error                     As Boolean

Dim registro                  As Integer

Dim ClaveAnterior             As String, SeCambio As Integer

Dim vTipoProceso              As Integer

Private Sub chk1_Click()

    If chk1.value = 1 Then
        vTipoProceso = 0
    Else
        vTipoProceso = 1
    End If

End Sub

Private Sub Form_Load()
    
    Ajusta Me
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    ArmadoGeneral
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set CATALOGO_DE_MATERIALES = Nothing
End Sub

Public Sub llenadatos()
    Text1 = mi_recordset("NúmMat").value
    Text2 = mi_recordset("DesMat").value
    Text3 = mi_recordset("Unimed").value

    If Text3 = "Pza" Then
        Option1.value = True
        Option2.value = False
        Option3.value = False
    ElseIf Text3 = "Mt" Then
        Option2.value = True
        Option1.value = False
        Option3.value = False
    Else
        Option3.value = True
        Option1.value = False
        Option2.value = False
    End If

    Text4 = mi_recordset("Mod").value
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "CveProceso"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "DesProceso"
    cboProceso.Text = Label7 & " -- " & Label8
    Text6 = mi_recordset("PrecioUni").value
    
    If Trim(mi_recordset.Fields("IncluirEnPatronaje")) = "S" Then
        chk1.value = 1
    Else
        chk1.value = 0
    End If

End Sub

Public Sub ArmadoGeneral()
    Error = False
    
    'Consulta para saber si ya existen Telas en la bd
    Call usersesion.Consulta("Execute Consulta266", mi_conexion, mi_recordset, Error, False)
     
    'Si hay registros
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

End Sub

Public Sub LimpiaControles()
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    cboProceso.Text = ""
    Option1.value = 0
    Option2.value = 0
    Option3.value = 0
    chk1.value = 0
End Sub

Public Sub HabilitaControles()
    Text1.Locked = True
    Text2.Locked = False
    Text3.Locked = False
    Text4.Locked = False
    Text5.Locked = False
    Text6.Locked = False
    cboProceso.Locked = False
    Option1.Enabled = True
    Option2.Enabled = True
    Option3.Enabled = True
    chk1.Enabled = True
End Sub

Public Sub InhabilitaControles()
    Text1.Locked = False
    Text2.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text5.Locked = True
    Text6.Locked = True
    cboProceso.Locked = True
    Option1.Enabled = False
    Option2.Enabled = False
    Option3.Enabled = False
    chk1.Enabled = False
        
End Sub

Public Sub TamañoControles()
    Text1.MaxLength = 4
    Text2.MaxLength = 50
    Text3.MaxLength = 3
    Text4.MaxLength = 30
    Text5.MaxLength = 3
    Text6.MaxLength = 5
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

Public Sub BotonesModificar()
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
  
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
        Text1.Text = ""
        'Añadir nuevo registro
        'Consulta que selecciona el ultimo No. de Material & _
         y le suma uno para el nuevo numero
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta267", mi_conexion, mi_recordset, False, False)
    
        Text1 = mi_recordset("MAXIMO").value
        mi_recordset.Close
        
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        HabilitaControles
        LimpiaControles
        Text2.SetFocus
        BotonesAgregar
        LlenaCboProceso
        
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()
    
    If Text2.Text = "" Then
        MsgBox "Proporcione la descripción del Material", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text4.Text = "" Then
        MsgBox "Proporcione el Modelo", vbInformation + vbOKOnly
        Text4.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    ElseIf cboProceso.Text = "" Then
        MsgBox "Seleccione un Proceso", vbInformation + vbOKOnly
        cboProceso.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else

        If Option1.value = True Then
            Text3.Text = "Pza"
        ElseIf Option2.value = True Then
            Text3.Text = "Mt"
        Else
            Text3.Text = "Par"
        End If
        
        If Text6.Text = "" Then
            Text6.Text = 0
        End If
              
        If Text5.Text = "" Then
            cboProceso_Click
        End If
        
        'Si el botón de agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            
            Error = False
            Call usersesion.Consulta("Execute Consulta268 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label100.DataSource = mi_recordset
            Label100.DataField = "NúmMat"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Si no existe
            If Label100 = "" Then
                Inserta = Inserta & "Execute Agregar50 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Text3.Text & "',"
                Inserta = Inserta & "'" & Text4.Text & "',"
                Inserta = Inserta & "" & Text5.Text & ","
                Inserta = Inserta & "" & Text6.Text & ","
                
                If vTipoProceso = 0 Then
                    Inserta = Inserta & "'" & "S" & "'"
                ElseIf vTipoProceso = 1 Then
                    Inserta = Inserta & "'" & "N" & "'"
                End If
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                
                'Si el registro es mayor a cero, se hizo la insercion correctamente
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation, "Uniformes Altima"
                    SeCambio = 0
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                End If

            Else
                MsgBox "El registro ya existe, no se puede guardar", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
            
        Else
            'En otro caso si el botón de Modificar esta editable
            
            Actualiza = "Execute Actualizar50 "
            Actualiza = Actualiza & "" & Text1 & ","
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Text3.Text & "',"
            Actualiza = Actualiza & "'" & Text4.Text & "',"
            Actualiza = Actualiza & "" & Text5.Text & ","
            Actualiza = Actualiza & "" & Text6.Text & ","
            
            If vTipoProceso = 0 Then
                Actualiza = Actualiza & "'" & "S" & "'"
            ElseIf vTipoProceso = 1 Then
                Actualiza = Actualiza & "'" & "N" & "'"
            End If
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                SeCambio = 0
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If
        End If
        
    End If

    ArmadoGeneral
        
End Sub

Private Sub cmdModificar_Click()

    'Si el boton de modificar no dice cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        BotonesModificar
        HabilitaControles
        Text2.SelLength = Len(Text2.Text)
        Text2.SetFocus

        Dim xtemporal

        xtemporal = cboProceso.Text
        LlenaCboProceso
        cboProceso.Text = xtemporal
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un Registro"
        
        ArmadoGeneral
        SeCambio = 0
        Text2.SetFocus
        
    End If

End Sub
    
Private Sub cmdBusquedaAvanzada_Click()

    Dim fBusqueda As BusquedaGral
    
    If SeCambio = 0 Then

        Set fBusqueda = New BusquedaGral
        NameConecction = 0
        Query = "Select * FROM TMateriales"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
        Else
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta269 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Material que busca no existe", vbCritical, "Uniformes Altima"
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
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If Text1 = "" Then
            MsgBox "Introduce un No. de Material para realizar la búsqueda.", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
        Else
        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta270 " & Text1, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Material que busca no existe", vbCritical, "Uniformes Altima"
                Text1 = ClaveAnterior
                SeCambio = 0
                Text2.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'si esta el registro, entra a los procedimiento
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

Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Procedimiento que sirve para la eliminacion de un material
        
        Elimina = "Execute Eliminar28 " & Text1 & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        'Si el registro es mayor a cero, se hizo la insercion correctamente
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
            .DoCmd.OpenReport "IMateriales", acViewPreview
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

Public Sub LlenaCboProceso()
    'Llena el combo de proceso
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta271", mi_conexion, mi_recordset, False, False)

    cboProceso.Clear

    If Not mi_recordset.BOF = True Then
        mi_recordset.MoveFirst

        Do While Not mi_recordset.EOF
            cboProceso.AddItem (mi_recordset.Fields(0) & " -- " & mi_recordset.Fields(1))
            mi_recordset.MoveNext
        Loop

        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub cboProceso_Click()

    Dim numero As String

    numero = cboProceso.Text
    numero = Left$(numero, 2)
    numero = RTrim(numero)
    Text5.Text = numero
End Sub

Private Sub cmdControles_Click(Index As Integer)
    'De acuerdo al control que se este seleccionando
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then llenadatos
    mi_recordset.Close
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    'Realiza la consulta buscando el material & _
     de acuerdo a lo que esta escrito en el text1
    
    Error = False
    Call usersesion.Consulta("Execute Consulta272", mi_conexion, mi_recordset, Error, False)

    mi_recordset.Find "NúmMat=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

Private Sub Text1_Click()
    
    If Text1 <> "" Then
        ClaveAnterior = Text1.Text
        SeCambio = 1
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

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cboProceso_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

