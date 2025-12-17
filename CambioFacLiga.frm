VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CambioFacLiga 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cambio de Número de Factura Liga"
   ClientHeight    =   2040
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4125
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2040
   ScaleWidth      =   4125
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   0
      Left            =   2415
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   120
      Width           =   1275
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   2415
      TabIndex        =   0
      Top             =   540
      Width           =   1275
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Aceptar"
      Height          =   735
      Index           =   0
      Left            =   885
      Picture         =   "CambioFacLiga.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cancelar"
      Height          =   735
      Index           =   1
      Left            =   2385
      Picture         =   "CambioFacLiga.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1140
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "CambioFacLiga.frx":1994
      Top             =   180
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Anterior Factura Liga:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   435
      TabIndex        =   5
      Top             =   120
      Width           =   1875
   End
   Begin VB.Label Label67 
      BackStyle       =   0  'Transparent
      Caption         =   "Nueva Factura Liga:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   435
      TabIndex        =   4
      Top             =   540
      Width           =   1875
   End
End
Attribute VB_Name = "CambioFacLiga"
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

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0 'Aceptar
            grabar
    End Select
    
    Unload Me
End Sub

Private Sub T1_GotFocus(Index As Integer)

    If Index <> 0 Then

        With T1(Index)
            .SelStart = Len(.Text)
            .BackColor = FocoGanado
            .ForeColor = FocoGanadoLetra
        End With

    End If

End Sub

Private Sub T1_LostFocus(Index As Integer)

    If Index <> 0 Then

        With T1(Index)
            .BackColor = FocoPerdido
            .ForeColor = FocoPerdidoLetra
        End With

        T1(Index).Text = Trim(T1(Index).Text)
    End If

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 1
                    Boton(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 0 To 2

                    If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                        If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    CargarInformacionInicial
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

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
  
    Set CambioFacLiga = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarCFDCambiarFactLiga " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                       
    If Not mi_recordset.EOF Then
        T1(0).Text = mi_recordset.Fields("NoFacturaLiga")
        Boton(0).Enabled = True
        T1(1).Enabled = True
        'T1(1).SetFocus
    Else
        Boton(0).Enabled = False
        T1(1).Enabled = False
    End If
                        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub grabar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Query = "Execute ActualizaFacturaLiga "
    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "" & T1(1).Text & ""
                        
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
    If registro > 0 Then
        'Verifica la existencia de la nueva factura liga en la tabla TTotParcialidades

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute VerificaExistenciaFacturaLiga " & T1(1).Text, mi_conexion, mi_recordset, False, False)

        If mi_recordset.EOF Then
            'Inserta el NoFactura Liga en TTotParcialidades

            Set mi_comando = New ADODB.Command

            Query = "Execute AgregarFacturaLiga " & T1(1).Text
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
        End If
        
        'Verifica la existencia de la anterior factura liga en la tabla TTotParcialidades
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute VerificaExistenciaFacturaLiga " & T1(0).Text, mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            'Verifica si en el registro de la factura liga de la tabla TTotParcialidades tiene parcialidades acumuladas.
            
            If mi_recordset.Fields("MontoTotalParc1") = 0 And mi_recordset.Fields("MontoTotalParc2") = 0 And mi_recordset.Fields("MontoTotalParc3") = 0 And mi_recordset.Fields("MontoTotalParc4") = 0 And mi_recordset.Fields("MontoTotalParc5") = 0 Then
                Query = "Execute EliminarFacturaLiga " & T1(0).Text
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            End If
        End If
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cambiando Factura Liga"
    Err.Clear
End Sub

