VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form SolicitudSastre 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8445
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   16440
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   16440
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   16
      Left            =   13560
      MaxLength       =   250
      TabIndex        =   72
      Top             =   1200
      Visible         =   0   'False
      Width           =   1755
   End
   Begin VB.Frame Frame2 
      Caption         =   "Sastre(s) Asignado(s)"
      Height          =   4755
      Left            =   13140
      TabIndex        =   64
      Top             =   2640
      Width           =   3135
      Begin VB.ListBox lstsastres 
         Height          =   3885
         Left            =   180
         Style           =   1  'Checkbox
         TabIndex        =   65
         Top             =   420
         Width           =   2775
      End
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   20
      Left            =   4080
      MaxLength       =   100
      TabIndex        =   63
      Top             =   720
      Width           =   3615
   End
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      Height          =   885
      Index           =   19
      Left            =   420
      MaxLength       =   250
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   61
      Top             =   5940
      Width           =   8430
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   15
      Left            =   11340
      MaxLength       =   20
      TabIndex        =   52
      Top             =   6540
      Width           =   1290
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   14
      Left            =   11340
      MaxLength       =   20
      TabIndex        =   51
      Top             =   5100
      Width           =   1290
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Saco"
      Height          =   255
      Index           =   16
      Left            =   11040
      TabIndex        =   50
      Top             =   6540
      Width           =   255
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Vestir"
      Height          =   255
      Index           =   15
      Left            =   11040
      TabIndex        =   49
      Top             =   6180
      Width           =   1395
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Casual"
      Height          =   255
      Index           =   14
      Left            =   11040
      TabIndex        =   48
      Top             =   5820
      Width           =   1215
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Saco"
      Height          =   255
      Index           =   13
      Left            =   11040
      TabIndex        =   47
      Top             =   5100
      Width           =   255
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Vestir"
      Height          =   255
      Index           =   12
      Left            =   11040
      TabIndex        =   46
      Top             =   4740
      Width           =   1275
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Casual"
      Height          =   255
      Index           =   11
      Left            =   11040
      TabIndex        =   45
      Top             =   4380
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Saco"
      Height          =   255
      Index           =   9
      Left            =   9240
      TabIndex        =   44
      Top             =   6900
      Width           =   255
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   13
      Left            =   9540
      MaxLength       =   20
      TabIndex        =   43
      Top             =   6900
      Width           =   1290
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Vestido"
      Height          =   255
      Index           =   8
      Left            =   9240
      TabIndex        =   42
      Top             =   6540
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Sweater"
      Height          =   255
      Index           =   7
      Left            =   9240
      TabIndex        =   41
      Top             =   6180
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Gabardina"
      Height          =   255
      Index           =   6
      Left            =   9240
      TabIndex        =   40
      Top             =   5820
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Abrigo"
      Height          =   255
      Index           =   5
      Left            =   9240
      TabIndex        =   39
      Top             =   5460
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Blusa"
      Height          =   255
      Index           =   4
      Left            =   9240
      TabIndex        =   38
      Top             =   5100
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Pantalón"
      Height          =   255
      Index           =   3
      Left            =   9240
      TabIndex        =   37
      Top             =   4740
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Falda"
      Height          =   255
      Index           =   2
      Left            =   9240
      TabIndex        =   36
      Top             =   4380
      Width           =   1035
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Chaleco"
      Height          =   255
      Index           =   1
      Left            =   9240
      TabIndex        =   35
      Top             =   4020
      Width           =   1035
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   12
      Left            =   7740
      MaxLength       =   2
      TabIndex        =   33
      Top             =   4860
      Width           =   1050
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   11
      Left            =   7740
      MaxLength       =   2
      TabIndex        =   32
      Top             =   4380
      Width           =   1050
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   10
      Left            =   7740
      MaxLength       =   2
      TabIndex        =   31
      Top             =   3900
      Width           =   1050
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   9
      Left            =   2820
      MaxLength       =   2
      TabIndex        =   30
      Top             =   4860
      Width           =   1050
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   7
      Left            =   4860
      TabIndex        =   29
      Top             =   4860
      Width           =   2595
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   6
      Left            =   4860
      TabIndex        =   28
      Top             =   4380
      Width           =   2595
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   5
      ItemData        =   "SolicitudSastre.frx":0000
      Left            =   4860
      List            =   "SolicitudSastre.frx":0002
      TabIndex        =   27
      Top             =   3900
      Width           =   2595
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   8
      Left            =   2820
      MaxLength       =   2
      TabIndex        =   26
      Top             =   4380
      Width           =   1050
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   7
      Left            =   2820
      MaxLength       =   2
      TabIndex        =   25
      Top             =   3900
      Width           =   1050
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   780
      MaxLength       =   5
      TabIndex        =   24
      Top             =   240
      Width           =   1575
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   1
      Left            =   1440
      TabIndex        =   3
      Top             =   3000
      Width           =   7395
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   6
      Left            =   10380
      MaxLength       =   100
      TabIndex        =   21
      Top             =   2160
      Width           =   2475
   End
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   5
      Left            =   1320
      MaxLength       =   50
      TabIndex        =   20
      Top             =   2160
      Width           =   4755
   End
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   4
      Left            =   1140
      MaxLength       =   250
      TabIndex        =   18
      Top             =   1680
      Width           =   11715
   End
   Begin MSComCtl2.DTPicker dt2 
      Height          =   285
      Left            =   6660
      TabIndex        =   15
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      CalendarBackColor=   14734277
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   -2147483637
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173015041
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   3
      Left            =   1260
      MaxLength       =   15
      TabIndex        =   5
      Top             =   720
      Width           =   1575
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   2
      Left            =   12000
      MaxLength       =   3
      TabIndex        =   4
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   8940
      MaxLength       =   5
      TabIndex        =   2
      Top             =   240
      Width           =   1575
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   7665
      MouseIcon       =   "SolicitudSastre.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "SolicitudSastre.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   7560
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   6495
      MouseIcon       =   "SolicitudSastre.frx":0FD8
      MousePointer    =   99  'Custom
      Picture         =   "SolicitudSastre.frx":12E2
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   7560
      Width           =   855
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "SolicitudSastre.frx":1FAC
      Left            =   960
      List            =   "SolicitudSastre.frx":1FAE
      TabIndex        =   1
      Top             =   1200
      Width           =   6735
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   900
      OleObjectBlob   =   "SolicitudSastre.frx":1FB0
      Top             =   7320
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   285
      Left            =   4080
      TabIndex        =   0
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      CalendarBackColor=   14734277
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   -2147483637
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173015041
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Internos"
      ClipControls    =   0   'False
      Height          =   4755
      Left            =   180
      TabIndex        =   23
      Top             =   2640
      Width           =   12675
      Begin VB.CheckBox Check1 
         Caption         =   "Saco"
         Height          =   255
         Index           =   10
         Left            =   10860
         TabIndex        =   69
         Top             =   1020
         Width           =   1035
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   300
         OleObjectBlob   =   "SolicitudSastre.frx":21E4
         TabIndex        =   62
         Top             =   3000
         Width           =   1155
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   9180
         OleObjectBlob   =   "SolicitudSastre.frx":225A
         TabIndex        =   60
         Top             =   300
         Width           =   3135
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   10860
         OleObjectBlob   =   "SolicitudSastre.frx":22CE
         TabIndex        =   59
         Top             =   660
         Width           =   1155
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   9060
         OleObjectBlob   =   "SolicitudSastre.frx":233E
         TabIndex        =   58
         Top             =   660
         Width           =   555
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   7680
         OleObjectBlob   =   "SolicitudSastre.frx":23A4
         TabIndex        =   57
         Top             =   1020
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   4680
         OleObjectBlob   =   "SolicitudSastre.frx":2414
         TabIndex        =   56
         Top             =   1020
         Width           =   2595
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "SolicitudSastre.frx":2484
         TabIndex        =   55
         Top             =   1020
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   360
         OleObjectBlob   =   "SolicitudSastre.frx":24F4
         TabIndex        =   54
         Top             =   1020
         Width           =   2415
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "SolicitudSastre.frx":257C
         TabIndex        =   53
         Top             =   420
         Width           =   915
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Saco"
         Height          =   255
         Index           =   0
         Left            =   9060
         TabIndex        =   34
         Top             =   1020
         Width           =   1035
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   195
         Left            =   1320
         OleObjectBlob   =   "SolicitudSastre.frx":25EE
         TabIndex        =   66
         Top             =   1320
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   195
         Left            =   1320
         OleObjectBlob   =   "SolicitudSastre.frx":265C
         TabIndex        =   67
         Top             =   1800
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   195
         Left            =   1320
         OleObjectBlob   =   "SolicitudSastre.frx":26CC
         TabIndex        =   68
         Top             =   2280
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   10860
         OleObjectBlob   =   "SolicitudSastre.frx":273E
         TabIndex        =   70
         Top             =   1380
         Width           =   1515
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   255
         Left            =   10860
         OleObjectBlob   =   "SolicitudSastre.frx":27AA
         TabIndex        =   71
         Top             =   2880
         Width           =   1515
      End
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Teléfono(s)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   9300
      TabIndex        =   22
      Top             =   2220
      Width           =   975
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dirigirse Con"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   19
      Top             =   2220
      Width           =   1095
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dirección"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   17
      Top             =   1740
      Width           =   825
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   8400
      TabIndex        =   16
      Top             =   300
      Width           =   480
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No Pedido:"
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
      Height          =   195
      Left            =   180
      TabIndex        =   14
      Top             =   780
      Width           =   960
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "No Personas"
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
      Height          =   195
      Left            =   10800
      TabIndex        =   13
      Top             =   300
      Width           =   1125
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Cita"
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
      Height          =   195
      Left            =   5580
      TabIndex        =   12
      Top             =   300
      Width           =   930
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Solicitud"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2640
      TabIndex        =   11
      Top             =   300
      Width           =   1410
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Folio:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   300
      Width           =   495
   End
   Begin VB.Label Label72 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agente"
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
      Height          =   195
      Left            =   3240
      TabIndex        =   9
      Top             =   780
      Width           =   615
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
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
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   1260
      Width           =   600
   End
End
Attribute VB_Name = "SolicitudSastre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : SolicitudSastre
' Desarrollador ------ : Lic. Rogelio Maldonado Cortés
' Fecha Creación ----- : 26/03/2012
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una Solicitud Sastre de la lista Solicitudes Sastres.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            : TSolicitudesSastres
'     Vistas            :
'     Stored Procedures :BuscarCliente, AgregarSolicitudSastre, ActualizarSolicitudSastre, EliminarSolicitudSastre,
'                        BuscarSolicitudSastre, NuevoIdentitySolicitudesSastres
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion       As New Procesos

Dim mi_conexion      As ADODB.Connection

Dim mi_recordset     As ADODB.Recordset

Dim mi_recordsetDesc As ADODB.Recordset

Dim mi_recordsetClon As ADODB.Recordset

Dim Query            As String

Dim mi_comando       As Command

Dim Error            As Boolean

Dim registro         As Integer

Dim xConta           As Integer

Dim XEmpresaId       As Integer

Dim vClienteId       As Integer

Dim vNombreC         As String

Dim vCalleC          As String

Dim vInteriorC       As String

Dim vColoniaC        As String

Dim vCPCliente       As String

Dim vDelMpioC        As String

Dim vEstadoC         As String

Dim vContactoC       As String

Dim vTelefonoC       As String

Dim vAgenteId        As Integer

Dim vNombreAgente    As String

Dim vDireccion       As String

Dim vActividadId     As Integer

Dim vGenero1         As Integer

Dim vGenero2         As Integer

Dim vGenero3         As Integer

Dim vTextoGenero1    As String

Dim vTextoGenero2    As String

Dim vTextoGenero3    As String

Dim vMaterialId1     As Integer

Dim vMaterialId2     As Integer

Dim vMaterialId3     As Integer

Dim vMensaje         As String

Dim vSastreId        As Integer

Dim vGeneroId        As Integer

Dim vTipoGenero      As String

Private Type TotalxGenero

    GeneroId As Integer
    Total As Integer

End Type

Dim aTotalxGenero()        As TotalxGenero

Dim nElementos             As Integer

Dim vNoItemcheck           As Boolean

Dim vCantidadGenero        As Integer

Dim vCajaNegra             As Boolean

Dim vTotalSastresAsignados As Integer

Dim vSeleccionoIndistinto  As Boolean

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1

            If oListado.Boton = "N" Then
                Query = "Execute EliminarIdentitySolicitudSastre " & oListado.RegistroId
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            End If

            Unload Me
           
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    Dim vTextoCombo As String
    
    '********************************************************************************
    'valida que no haya sastres asignados al genero previamente seleccionado en el combo
        
    '    Select Case Index
    '
    '        Case 2 To 4
    '
    '            If Index = 2 Then
    '                vTextoCombo = vTextoGenero1
    '            ElseIf Index = 3 Then
    '                vTextoCombo = vTextoGenero2
    '            ElseIf Index = 4 Then
    '                vTextoCombo = vTextoGenero3
    '            End If
    '
    '            If Not ValidarTotalGenerosSeleccionados(Index, vTextoCombo, "Combo") Then
    '                combo1(Index).Text = vTextoCombo
    '
    '                MsgBox "No se puede cambiar el tipo de género debido a que esta asignado màs de un sastre", Box_Exclamacion, "Validación cambio de tipo de género sastre"
    '
    '                If combo1(Index).Enabled Then
    '                    combo1(Index).SetFocus
    '                End If
    '
    '                Exit Sub
    '            End If
    '
    '    End Select
    
    '********************************************************************************
    
    If Index = 0 Then

        vClienteId = Combo1(Index).ItemData(Combo1(Index).ListIndex)

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarCliente " & vClienteId, mi_conexion, mi_recordset, False, False)

        If Not mi_recordset.EOF Then
            vCalleC = Trim(mi_recordset.Fields("Calle"))
            vInteriorC = Trim(mi_recordset.Fields("Interior"))
            vColoniaC = Trim(mi_recordset.Fields("Colonia"))
            vCPCliente = Trim(mi_recordset.Fields("CodigoPostal"))
            vDelMpioC = Trim(mi_recordset.Fields("DelMpio"))
            vEstadoC = Trim(mi_recordset.Fields("Estado"))

            T1(5).Text = Trim(mi_recordset.Fields("Contacto"))
            T1(6).Text = Trim(mi_recordset.Fields("Telefono"))
            vAgenteId = mi_recordset.Fields("NumAgente")
            T1(20).Text = Trim(mi_recordset.Fields("NombreAgente"))

            'Dirección completa

            T1(4).Text = vCalleC & "," & vInteriorC & "," & vColoniaC & "," & vCPCliente & "," & vDelMpioC & "," & vEstadoC
        Else
            MsgBox "El cliente no existe", Box_Error, "Seleccion de cliente"
            LlenaCombo1 0
            T1(5).Text = ""
            T1(6).Text = ""
            T1(20).Text = ""
            T1(4).Text = ""
        End If
        
    ElseIf Index = 1 Then
        vActividadId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
        '    ElseIf Index = 2 Then
        '        vGeneroId1 = combo1(Index).ItemData(combo1(Index).ListIndex)
        '        vTextoGenero1 = combo1(Index).Text
        '    ElseIf Index = 3 Then
        '        vGeneroId2 = combo1(Index).ItemData(combo1(Index).ListIndex)
        '        vTextoGenero2 = combo1(Index).Text
        '    ElseIf Index = 4 Then
        '        vGeneroId3 = combo1(Index).ItemData(combo1(Index).ListIndex)
        '        vTextoGenero3 = combo1(Index).Text
    ElseIf Index = 5 Then
        vMaterialId1 = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 6 Then
        vMaterialId2 = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 7 Then
        vMaterialId3 = Combo1(Index).ItemData(Combo1(Index).ListIndex)

    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Function ValidarTotalGenerosSeleccionados(pIndex As Integer, _
                                                  pTextoGenero As String) As Boolean

    Dim vTemporalId    As Integer

    Dim vTotalCantidad As Integer
    
    'Obtiene el total de los generos seleccionados en los combos de genereo de sastre
    
    vTotalCantidad = 0
    
    'Dependiendo de la seleccion en textbox del genero de sastre, se obtiene el Id del tipo de genero
    
    If pIndex = 7 Then
        vTemporalId = vGenero1
        vTotalCantidad = T1(7).Text
    ElseIf pIndex = 8 Then
        vTemporalId = vGenero2
        vTotalCantidad = T1(8).Text
    ElseIf pIndex = 9 Then
        vTemporalId = vGenero3
        vTotalCantidad = T1(9).Text
    End If
    
    'Comprueba que en listbox de sastres, tenga por lo menos 1 sastre seleccionado para el tipo de genero
    'elegido en el combo de generos de sastre
     
    For xConta = LBound(aTotalxGenero) + 1 To UBound(aTotalxGenero)

        If aTotalxGenero(xConta).GeneroId = vTemporalId Then
            If vTotalCantidad < aTotalxGenero(xConta).Total Then
                ValidarTotalGenerosSeleccionados = False
            Else
                ValidarTotalGenerosSeleccionados = True
            End If
            
            Exit Function
        
        ElseIf vTemporalId = 3 Then

            If vTotalCantidad < vTotalSastresAsignados Then
                ValidarTotalGenerosSeleccionados = False
            Else
                ValidarTotalGenerosSeleccionados = True
            End If
            
            Exit Function

        End If

    Next

    ValidarTotalGenerosSeleccionados = True
End Function

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    'No permite que el usuario salga por el boton cerrar de la ventana superior derecha. De lo contrario permitiría un registro
    'en blanco (este error ya se corrigio eliminando el registro en blanco en el boton salir)

    If UnloadMode = 0 Then Cancel = 1
End Sub

Private Sub lstsastres_ItemCheck(Item As Integer)

    Dim xtotal          As Integer

    Dim xtotalPorGenero As Integer
    
    xtotal = 0
    xtotalPorGenero = 0
    
    If vNoItemcheck Then
        vSastreId = lstsastres.ItemData(Item)
    
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarGeneroSastre " & vSastreId, mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            '            If Len(Trim$(T1(9).Text)) > 0 And T1(9).Text > 0 And vGenero3 = 3 Then
            '                vGeneroId = 3
            '                vTipoGenero = "Indistinto"
            '            Else
            '                vGeneroId = mi_recordset.Fields("GeneroId")
            '                vTipoGenero = mi_recordset.Fields("TipoGenero")
            '            End If
            
            If Len(Trim$(T1(9).Text)) > 0 Then
                If T1(9).Text > 0 And vGenero3 = 3 Then
                    vGeneroId = 3
                    vTipoGenero = "Indistinto"
                Else
                    vGeneroId = mi_recordset.Fields("GeneroId")
                    vTipoGenero = mi_recordset.Fields("TipoGenero")
                End If

            Else
                vGeneroId = mi_recordset.Fields("GeneroId")
                vTipoGenero = mi_recordset.Fields("TipoGenero")
            End If

        Else
            vGeneroId = 3
            vTipoGenero = "Indistinto"
        End If
        
        '*******************************************************************************
        
        If lstsastres.Selected(Item) Then
            'Valida que se tenga seleccionado el tipo de genero de sastre en los combos para la seleccion de un
            'sastre en el listbox "lstsastres"
            
            If vGenero1 = vGeneroId Then
                xtotal = T1(7).Text
            End If

            If vGenero2 = vGeneroId Then
                xtotal = T1(8).Text
            End If

            '            If Len(Trim$(T1(9).Text)) > 0 And T1(9).Text > 0 And vGenero3 = 3 Then
            '                xtotal = T1(9).Text
            '            End If

            If Len(Trim$(T1(9).Text)) > 0 Then
                If T1(9).Text > 0 And vGenero3 = 3 Then
                    xtotal = T1(9).Text
                End If
            End If

            'Acumula el total de sastres por tipo genero

            aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, vGeneroId, True)

            'Obtiene del array el valor total por genero de sastre

            For xConta = LBound(aTotalxGenero) + 1 To UBound(aTotalxGenero)

                If aTotalxGenero(xConta).GeneroId = vGeneroId Then
                    xtotalPorGenero = aTotalxGenero(xConta).Total

                    Exit For

                End If

            Next

            '            If (Len(Trim$(T1(9).Text)) > 0 And T1(9).Text > 0 And vGenero3 = 3 And vTotalSastresAsignados > xtotal) Or (xtotalPorGenero > xtotal) Then
            '                If xtotal = 0 Then
            '                    MsgBox "La cantidad de tipo de género " & vTipoGenero & " debe de ser mayor a cero", Box_Exclamacion, "Validación de cantidad de sastres seleccionados"
            '                Else
            '                    MsgBox "No se puede asignar màs de " & xtotal & " sastre(s) para el género " & vTipoGenero, Box_Exclamacion, "Validación de sastres seleccionados"
            '                End If
            '
            '                lstsastres.Selected(Item) = False
            '                aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, vGeneroId, False)
            '            End If
            
            If Len(Trim$(T1(9).Text)) > 0 Then
                If (T1(9).Text > 0 And vGenero3 = 3 And vTotalSastresAsignados > xtotal) Or (xtotalPorGenero > xtotal) Then
                    If xtotal = 0 Then
                        MsgBox "La cantidad de tipo de género " & vTipoGenero & " debe de ser mayor a cero", Box_Exclamacion, "Validación de cantidad de sastres seleccionados"
                    Else
                        MsgBox "No se puede asignar màs de " & xtotal & " sastre(s) para el género " & vTipoGenero, Box_Exclamacion, "Validación de sastres seleccionados"
                    End If
    
                    lstsastres.Selected(Item) = False
                    aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, vGeneroId, False)
                End If

            Else
            
            End If

        Else
            'Resta el total de sastres por tipo genero
        
            aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, vGeneroId, False)
        End If
        
    End If

End Sub

Private Sub T1_Change(Index As Integer)

    Dim vTextoCombo    As String

    Dim vTotalCantidad As Integer
    
    If vSeleccionoIndistinto Then

        'vSeleccionoIndistinto = False
        Exit Sub

    End If
    
    '********************************************************************************
    'valida que no haya sastres asignados al genero previamente seleccionado en el combo
    
    Select Case Index
    
        Case 7 To 9

            If Len(T1(Index).Text) <= 0 Then

                Exit Sub

            End If
            
            If Index = 7 Then
                'vSeleccionoIndistinto = False
                vTextoCombo = "Femenino"

                If Not vCajaNegra Then

                    Exit Sub

                End If
                
                'T1(9).Text = 0
            ElseIf Index = 8 Then
                'vSeleccionoIndistinto = False
                vTextoCombo = "Masculino"

                If Not vCajaNegra Then

                    Exit Sub

                End If
                
                'T1(9).Text = 0
            ElseIf Index = 9 Then
                'vSeleccionoIndistinto = False
                vTextoCombo = "Indistinto"

                If Not vCajaNegra Then

                    Exit Sub

                End If
            
                'T1(7).Text = 0
                'T1(8).Text = 0
                
            End If
        
            If Not ValidarTotalGenerosSeleccionados(Index, vTextoCombo) Then
                MsgBox "El total del género sastre " & vTextoCombo & Chr(10) & "NO puede ser menor a los sastres asignado(s)", Box_Exclamacion, "Validación cambio de cantidad tipo de género sastre"
                
                vSeleccionoIndistinto = True
                T1(Index).Text = vCantidadGenero
                vSeleccionoIndistinto = False
                
                If T1(Index).Enabled Then
                    T1(Index).SetFocus
                End If
                
                Exit Sub

            Else

                If Index = 7 Or Index = 8 Then
                    vSeleccionoIndistinto = True
                    T1(9).Text = 0
                    vSeleccionoIndistinto = False
                ElseIf Index = 9 Then
                    vSeleccionoIndistinto = True
                    T1(7).Text = 0
                    T1(8).Text = 0
                    vSeleccionoIndistinto = False
                End If
            End If
        
    End Select

End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)

        Select Case Index
             
            Case 7 To 9

                If Len(T1(Index).Text) <= 0 Then
                    T1(Index).Text = 0
                End If
        
                vCantidadGenero = T1(Index).Text
                
                If Index = 7 Then
                    vGenero1 = 1
                ElseIf Index = 8 Then
                    vGenero2 = 2
                ElseIf Index = 9 Then
                    vGenero3 = 3
                End If

        End Select
         
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra

    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)

        Select Case Index
        
                '            Case 3
                '
                '                'Valída cuando exista un número de pedido vacío
                '                If Len(Trim(T1(3).Text)) <= 0 Then
                '                    MsgBox "Ingrese un número de pedido", Box_Error, "Seleccion de número de pedido"
                '                    T1(3).SetFocus
                '                    Exit Sub
                '                Else
                '                    Set mi_recordset = New ADODB.Recordset
                '                    Call usersesion.Consulta("Execute BuscarPedido '" & Trim(T1(3).Text) & "'", mi_conexion, mi_recordset, False, False)
                '
                '                    If Not mi_recordset.EOF Then
                '                       vClienteId = mi_recordset.Fields("NumCliente")
                '                       'vClienteId = combo1(Index).ItemData(combo1(Index).ListIndex)
                '                    Else
                '                        MsgBox "El número de Pedido no existe", Box_Error, "Seleccion de número de pedido"
                '                        vClienteId = 0
                '                        T1(3).SetFocus
                '                        Exit Sub
                '                    End If
                '                End If
                '
                '
                '                Set mi_recordset = New ADODB.Recordset
                '                Call usersesion.Consulta("Execute BuscarCliente " & vClienteId, mi_conexion, mi_recordset, False, False)
                '
                '                If Not mi_recordset.EOF Then
                '                    vCalleC = Trim(mi_recordset.Fields("Calle"))
                '                    vInteriorC = Trim(mi_recordset.Fields("Interior"))
                '                    vColoniaC = Trim(mi_recordset.Fields("Colonia"))
                '                    vCPCliente = Trim(mi_recordset.Fields("CodigoPostal"))
                '                    vDelMpioC = Trim(mi_recordset.Fields("DelMpio"))
                '                    vEstadoC = Trim(mi_recordset.Fields("Estado"))
                '
                '                    T1(16).Text = Trim(mi_recordset.Fields("NomCliente"))
                '                    T1(5).Text = Trim(mi_recordset.Fields("Contacto"))
                '                    T1(6).Text = Trim(mi_recordset.Fields("Telefono"))
                '                    vAgenteId = mi_recordset.Fields("NumAgente")
                '                    T1(20).Text = Trim(mi_recordset.Fields("NombreAgente"))
                '
                '                    'Dirección completa
                '
                '                    T1(4).Text = vCalleC & "," & vInteriorC & "," & vColoniaC & "," & vCPCliente & "," & vDelMpioC & "," & vEstadoC
                '                Else
                '                    MsgBox "El cliente no existe", Box_Error, "Seleccion de cliente"
                '                    'LlenaCombo1 0
                '                    T1(16).Text = ""
                '                    T1(5).Text = ""
                '                    T1(6).Text = ""
                '                    T1(20).Text = ""
                '                    T1(4).Text = ""
                '                End If

            Case 7 To 9

                If Len(T1(Index).Text) <= 0 Then
                    T1(Index).Text = vCantidadGenero
                End If

        End Select

        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)

    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                    '                Case 3
                    '                    T1_Validate (Index)
                    '                    T1(Index + 1).SetFocus
                Case 1 To 18
                    T1(Index + 1).SetFocus

                Case 19

                    If (T1(1).Enabled) Then
                        T1(1).SetFocus
                    End If

            End Select

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case Else

            Select Case Index

                Case 1

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Or KeyAscii = 58 Then  'Solo numeros, backspace y dos puntos
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

                Case 2, 7 To 12 '

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Then 'Solo admite numeros y backspace
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

            End Select
    End Select
    
End Sub

Private Sub Form_Activate()

    Select Case oListado.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ReDim aTotalxGenero(0)
    
    Call LlenaSastres
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    
    LlenaCombo1 0 'Cliente
    LlenaCombo1 1 'Actividad
    
    '    For xConta = 2 To 4 'Genero
    '        LlenaCombo1 xConta
    '    Next
    
    For xConta = 5 To 7 'Material
        LlenaCombo1 xConta
    Next
        
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
    
    If mi_recordset.State = 1 Then
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set SolicitudSastre = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

Private Sub ValoresIniciales()
    vClienteId = 0
    vAgenteId = 0
    vActividadId = 0
    vGenero1 = 0
    vGenero2 = 0
    vGenero3 = 0
    vMaterialId1 = 0
    vMaterialId2 = 0
    vMaterialId3 = 0
    
    dt1.value = Format(Now(), "dd/mm/yyyy")
    dt2.value = Format(Now(), "dd/mm/yyyy")

    For xConta = Combo1.LBound To Combo1.UBound

        If xConta < 2 Or xConta > 4 Then
            Combo1(xConta).Text = ""
        End If

    Next

    For xConta = T1.LBound To T1.UBound

        If xConta < 16 Or xConta > 18 Then
            T1(xConta).Text = ""
        End If

    Next
  
    Select Case UCase(vMenuSolicitudSastre)

        Case "VENTAS"
            SolicitudSastre.Width = 13185

        Case "SERVICIOALCLIENTE"
            SolicitudSastre.Width = 16530
    End Select
    
    vCajaNegra = False
    vTotalSastresAsignados = 0
    vSeleccionoIndistinto = True
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    Boton(0).Enabled = Activar
    
    dt1.Enabled = False
    dt2.Enabled = Activar
    
    For xConta = Combo1.LBound To Combo1.UBound

        If xConta < 2 Or xConta > 4 Then
            Combo1(xConta).Enabled = Activar
        End If

    Next

    For xConta = Check1.LBound To Check1.UBound
        Check1(xConta).Enabled = Activar
    Next

    For xConta = T1.LBound To T1.UBound

        Select Case xConta

            Case 0
                T1(xConta).Locked = True
                T1(xConta).BackColor = CampoInactivo
                T1(xConta).ForeColor = CampoInactivoLetra
            
            Case 20
                T1(xConta).Locked = True
                T1(xConta).BackColor = CampoInactivo
                T1(xConta).ForeColor = CampoInactivoLetra

            Case Else

                If xConta < 16 Or xConta > 18 Then
                    T1(xConta).Enabled = Activar
                    T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
                    T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
                End If

        End Select

    Next
    
End Sub

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Cliente
        vClienteId = 0
        vAgenteId = 0
        xQuery = "Execute ComboClientes"
    ElseIf pIndice = 1 Then 'Actividad
        vActividadId = 0
        xQuery = "Execute ComboActividades"
        '    ElseIf pIndice = 2 Or pIndice = 3 Or pIndice = 4 Then 'Genero sastre
        '        vGeneroId1 = 0
        '        vGeneroId2 = 0
        '        vGeneroId3 = 0
        '        xQuery = "Execute ComboGeneros"
    ElseIf pIndice = 5 Or pIndice = 6 Or pIndice = 7 Then 'Material Sastre
        vMaterialId1 = 0
        vMaterialId2 = 0
        vMaterialId3 = 0
        xQuery = "Execute ComboMaterialesSastres"
    End If
    
    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .Text = "Sin Definir"

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

    End With

End Sub

Private Sub Nuevo()
    Controles1 True

    dt1.value = Format(Now(), "dd/mm/yyyy")
    dt2.value = Format(Now(), "dd/mm/yyyy")

    If T1(1).Enabled Then
        T1(1).SetFocus
    End If
    
    'Crea un nuevo registro en la tabla TSolicitudesSastres
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute NuevoIdentitySolicitudesSastres", mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        oListado.RegistroId = mi_recordset.Fields("Identity")
        T1(0).Text = oListado.RegistroId
    Else
        oListado.RegistroId = 0
    End If
    
    vNoItemcheck = True
    vSeleccionoIndistinto = False        'Rogelio
    vCajaNegra = True                   'Rogelio
End Sub

Private Sub guardar()

    Dim vnSolicitudId As Integer

    Dim vsSastres     As String
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If
    
    '***********************************************************************************
    
    If oListado.Boton = "N" Then
        'Guarda la información principal de la SolicitudSastre
        
        xQuery = "Execute AgregarSolicitudSastre "
        xQuery = xQuery & "" & oListado.RegistroId & ","
        xQuery = xQuery & "'" & dt1.value & "',"   'FechaSolicitud
        xQuery = xQuery & "'" & dt2.value & "',"   'FechaCita
        xQuery = xQuery & "'" & T1(1).Text & "',"  'HoraCita
        xQuery = xQuery & "'" & T1(2).Text & "',"  'No Personas
        xQuery = xQuery & "" & vClienteId & ","    'ClienteId
        xQuery = xQuery & "'" & T1(3).Text & "',"  'No Pedido
        xQuery = xQuery & "'" & T1(4).Text & "',"  'Direccion
        xQuery = xQuery & "'" & T1(5).Text & "',"  'Dirigirse Con
        xQuery = xQuery & "'" & T1(6).Text & "',"  'Telefonos
        xQuery = xQuery & "" & vActividadId & ","  'TipoActividadId
        xQuery = xQuery & "1,"    'GeneroIdSastre1
        xQuery = xQuery & "" & IIf(Len(Trim(T1(7).Text)) > 0, T1(7).Text, 0) & "," 'CantidadSastre1
        xQuery = xQuery & "2,"    'GeneroIdSastre2
        xQuery = xQuery & "" & IIf(Len(Trim(T1(8).Text)) > 0, T1(8).Text, 0) & ","  'CantidadSastre2
        xQuery = xQuery & "3,"    'GeneroIdSastre3
        xQuery = xQuery & "" & IIf(Len(Trim(T1(9).Text)) > 0, T1(9).Text, 0) & ","  'CantidadSastre3
        xQuery = xQuery & "" & vMaterialId1 & ","   'MaterialSastreId1
        xQuery = xQuery & "" & IIf(Len(Trim(T1(10).Text)) > 0, T1(10).Text, 0) & ","  'CantidadMaterial1
        xQuery = xQuery & "" & vMaterialId2 & ","   'MaterialSastreId2
        xQuery = xQuery & "" & IIf(Len(Trim(T1(11).Text)) > 0, T1(11).Text, 0) & ","  'CantidadMaterial2
        xQuery = xQuery & "" & vMaterialId3 & ","   'MaterialSastreId3
        xQuery = xQuery & "" & IIf(Len(Trim(T1(12).Text)) > 0, T1(12).Text, 0) & ","  'CantidadMaterial3
        
        xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"    'DamaSaco
        xQuery = xQuery & "'" & IIf(Check1(1).value = 1, "S", "N") & "',"    'DamaChaleco
        xQuery = xQuery & "'" & IIf(Check1(2).value = 1, "S", "N") & "',"    'DamaFalda
        xQuery = xQuery & "'" & IIf(Check1(3).value = 1, "S", "N") & "',"    'DamaPantalon
        xQuery = xQuery & "'" & IIf(Check1(4).value = 1, "S", "N") & "',"    'DamaBlusa
        xQuery = xQuery & "'" & IIf(Check1(5).value = 1, "S", "N") & "',"    'DamaAbrigo
        xQuery = xQuery & "'" & IIf(Check1(6).value = 1, "S", "N") & "',"    'DamaGabardina
        xQuery = xQuery & "'" & IIf(Check1(7).value = 1, "S", "N") & "',"    'DamaSweater
        xQuery = xQuery & "'" & IIf(Check1(8).value = 1, "S", "N") & "',"    'DamaVestido
        xQuery = xQuery & "'" & IIf(Check1(9).value = 1, "S", "N") & "',"    'DamaOtro1
        xQuery = xQuery & "'" & T1(13).Text & "',"                           'DamaTextoOtro1
        
        xQuery = xQuery & "'" & IIf(Check1(10).value = 1, "S", "N") & "',"   'CaballeroSaco
        
        xQuery = xQuery & "'" & IIf(Check1(11).value = 1, "S", "N") & "',"   'CaballeroCamisaCasual
        xQuery = xQuery & "'" & IIf(Check1(12).value = 1, "S", "N") & "',"   'CaballeroCamisaVestir
        xQuery = xQuery & "'" & IIf(Check1(13).value = 1, "S", "N") & "',"   'CaballeroCamisaAbierto
        xQuery = xQuery & "'" & T1(14).Text & "',"                           'CaballeroTextoOtro1
        
        xQuery = xQuery & "'" & IIf(Check1(14).value = 1, "S", "N") & "',"   'CaballeroPantalonCasual
        xQuery = xQuery & "'" & IIf(Check1(15).value = 1, "S", "N") & "',"   'CaballeroPantalonVestir
        xQuery = xQuery & "'" & IIf(Check1(16).value = 1, "S", "N") & "',"   'CaballeroPantalonAbierto
        xQuery = xQuery & "'" & T1(15).Text & "',"                           'CaballeroTextoOtro2
        
        xQuery = xQuery & "'" & T1(19).Text & "',"                           'Comentarios
        xQuery = xQuery & "'" & oListado.Usuario & "'"                       'CreadoPor
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If
        
        If UCase(vMenuSolicitudSastre) = "VENTAS" Then
            'Notificación por E-mail cuando es Nueva la Solicitud de Sastre
            
            vMensaje = "Solicitud elaborada por el usuario: " & oListado.Usuario & " - " & Format(Now(), "dd/mm/yyyy hh:mm:ss") & vbCrLf & vbCrLf & "Para asignar sastre(s) ó modificar la información de la solicitud, deberá entrar en el sistema altima en " & "el menú: Servicio al Cliente y seleccionar la Aplicación: Asignación de Sastre(s)"
            
            EnviarEmail "sistemas@uniformes-altima.com.mx", "Sistema Altima", "sistemas@uniformes-altima.com.mx", "", "Nueva Solicitud de Sastre con Folio: " & oListado.RegistroId, vMensaje, ""
        End If
        
    ElseIf oListado.Boton = "C" Then
        'Actualiza la información principal de la Solicitud Sastre
        
        xQuery = "Execute ActualizarSolicitudSastre "
        xQuery = xQuery & "" & oListado.RegistroId & ","
        xQuery = xQuery & "'" & dt1.value & "',"   'FechaSolicitud
        xQuery = xQuery & "'" & dt2.value & "',"   'FechaCita
        xQuery = xQuery & "'" & T1(1).Text & "',"  'HoraCita
        xQuery = xQuery & "'" & T1(2).Text & "',"  'No Personas
        xQuery = xQuery & "" & vClienteId & ","    'ClienteId
        xQuery = xQuery & "'" & T1(3).Text & "',"  'No Pedido
        xQuery = xQuery & "'" & T1(4).Text & "',"  'Direccion
        xQuery = xQuery & "'" & T1(5).Text & "',"  'Dirigirse Con
        xQuery = xQuery & "'" & T1(6).Text & "',"  'Telefonos
        xQuery = xQuery & "" & vActividadId & ","  'TipoActividadId
        xQuery = xQuery & "1,"    'GeneroIdSastre1
        xQuery = xQuery & "" & IIf(Len(Trim(T1(7).Text)) > 0, T1(7).Text, 0) & ","  'CantidadSastre1
        xQuery = xQuery & "2,"    'GeneroIdSastre2
        xQuery = xQuery & "" & IIf(Len(Trim(T1(8).Text)) > 0, T1(8).Text, 0) & ","  'CantidadSastre2
        xQuery = xQuery & "3,"    'GeneroIdSastre3
        xQuery = xQuery & "" & IIf(Len(Trim(T1(9).Text)) > 0, T1(9).Text, 0) & ","  'CantidadSastre3
        xQuery = xQuery & "" & vMaterialId1 & ","   'MaterialSastreId1
        xQuery = xQuery & "" & IIf(Len(Trim(T1(10).Text)) > 0, T1(10).Text, 0) & ","  'CantidadMaterial1
        xQuery = xQuery & "" & vMaterialId2 & ","   'MaterialSastreId2
        xQuery = xQuery & "" & IIf(Len(Trim(T1(11).Text)) > 0, T1(11).Text, 0) & ","  'CantidadMaterial2
        xQuery = xQuery & "" & vMaterialId3 & ","   'MaterialSastreId3
        xQuery = xQuery & "" & IIf(Len(Trim(T1(12).Text)) > 0, T1(12).Text, 0) & ","  'CantidadMaterial3
        xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"    'DamaSaco
        xQuery = xQuery & "'" & IIf(Check1(1).value = 1, "S", "N") & "',"    'DamaChaleco
        xQuery = xQuery & "'" & IIf(Check1(2).value = 1, "S", "N") & "',"    'DamaFalda
        xQuery = xQuery & "'" & IIf(Check1(3).value = 1, "S", "N") & "',"    'DamaPantalon
        xQuery = xQuery & "'" & IIf(Check1(4).value = 1, "S", "N") & "',"    'DamaBlusa
        xQuery = xQuery & "'" & IIf(Check1(5).value = 1, "S", "N") & "',"    'DamaAbrigo
        xQuery = xQuery & "'" & IIf(Check1(6).value = 1, "S", "N") & "',"    'DamaGabardina
        xQuery = xQuery & "'" & IIf(Check1(7).value = 1, "S", "N") & "',"    'DamaSweater
        xQuery = xQuery & "'" & IIf(Check1(8).value = 1, "S", "N") & "',"    'DamaVestido
        xQuery = xQuery & "'" & IIf(Check1(9).value = 1, "S", "N") & "',"    'DamaOtro1
        xQuery = xQuery & "'" & T1(13).Text & "',"                           'DamaTextoOtro1
        
        xQuery = xQuery & "'" & IIf(Check1(10).value = 1, "S", "N") & "',"   'CaballeroSaco
        
        xQuery = xQuery & "'" & IIf(Check1(11).value = 1, "S", "N") & "',"   'CaballeroCamisaCasual
        xQuery = xQuery & "'" & IIf(Check1(12).value = 1, "S", "N") & "',"   'CaballeroCamisaVestir
        xQuery = xQuery & "'" & IIf(Check1(13).value = 1, "S", "N") & "',"   'CaballeroCamisaAbierto
        xQuery = xQuery & "'" & T1(14).Text & "',"                           'CaballeroTextoOtro1
        
        xQuery = xQuery & "'" & IIf(Check1(14).value = 1, "S", "N") & "',"   'CaballeroPantalonCasual
        xQuery = xQuery & "'" & IIf(Check1(15).value = 1, "S", "N") & "',"   'CaballeroPantalonVestir
        xQuery = xQuery & "'" & IIf(Check1(16).value = 1, "S", "N") & "',"   'CaballeroPantalonAbierto
        xQuery = xQuery & "'" & T1(15).Text & "',"                           'CaballeroTextoOtro2
        
        xQuery = xQuery & "'" & T1(19).Text & "',"                           'Comentarios
        xQuery = xQuery & "'" & oListado.Usuario & "'"                       'ModificadoPor
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If

        If UCase(vMenuSolicitudSastre) = "VENTAS" Then
            'Notificación por E-mail cuando es Modificada la Solicitud de Sastre
            
            vMensaje = "Solicitud modificada por el usuario: " & oListado.Usuario & " - " & Format(Now(), "dd/mm/yyyy hh:mm:ss") & vbCrLf & vbCrLf & "Para asignar sastre(s) ó modificar la información de la solicitud, deberá entrar en el sistema altima en " & "el menú: Servicio al Cliente y seleccionar la Aplicación: Asignación de Sastre(s)"
            
            EnviarEmail "sistemas@uniformes-altima.com.mx", "Sistema Altima", "sistemas@uniformes-altima.com.mx", "", "Modificación de Solicitud de Sastre con Folio: " & oListado.RegistroId, vMensaje, ""
        End If
    End If

    'La variable "Registro", en los dos procedimientos almacenados anteriores _
     devuelve el Identity que se agregó o modificó.
    
    If UCase(vMenuSolicitudSastre) = "SERVICIOALCLIENTE" Then
        If registro > 0 Then
            '***********************************************************************************
            'Almacena la relaciòn de los sastres con la solicitud de sastres en la tabla TasignacionesSastres
            
            vnSolicitudId = registro
          
            If oListado.Boton = "C" Or oListado.Boton = "N" Then
                xQuery = "Exec EliminarAsignacionSastres " & vnSolicitudId
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, False)
            End If
          
            For xConta = 0 To lstsastres.ListCount - 1

                If lstsastres.Selected(xConta) Then
                    xQuery = "Exec AgregarAsignacionSastre " & vnSolicitudId & ", " & lstsastres.ItemData(xConta)
                    Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, False)
                
                End If

            Next
          
            '***********************************************************************************
            'Concatena todos los sastres seleccionados y los almacena en el campo TsolicitudesSastres.Sastres
            
            vsSastres = ""
                
            For xConta = 0 To lstsastres.ListCount - 1

                If lstsastres.Selected(xConta) Then
                    vsSastres = vsSastres & Trim(lstsastres.List(xConta)) & ", "
                End If

            Next
                
            If Len(vsSastres) > 0 Then
                vsSastres = Left(vsSastres, Len(vsSastres) - 2)
                
                xQuery = "Execute AgregarSastresASolicitudSastre "
                xQuery = xQuery & "" & vnSolicitudId & ","
                xQuery = xQuery & "'" & vsSastres & "',"
                xQuery = xQuery & "'" & oListado.Usuario & "'"
                    
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            End If
            
            '***********************************************************************************
        End If
    End If
    
    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion   As String

    Dim vnCont           As Integer

    Dim vnTotalSeleccion As Integer
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If UCase(vMenuSolicitudSastre) = "SERVICIOALCLIENTE" Then
        vnTotalSeleccion = 0
        
        For vnCont = 0 To lstsastres.ListCount - 1

            If lstsastres.Selected(vnCont) Then vnTotalSeleccion = vnTotalSeleccion + 1
        Next
        
        If vnTotalSeleccion = 0 Then
            MsgBox "Es necesario seleccionar al menos un sastre", Box_Exclamacion, "Aviso"
            ValidaCampos = False

            Exit Function

        End If
    End If
    
    '***********************************************************************************************
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Folio"
        '        If T1(0).Enabled Then
        '            T1_GotFocus 0
        '            T1(0).SetFocus
        '        End If
        
    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Hora"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If
        
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "No Personas"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(2).SetFocus
        End If
        
        '    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        '        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "No Pedido"
        '        If T1(3).Enabled Then
        '            T1_GotFocus 3
        '            T1(3).SetFocus
        '        End If
        
    ElseIf Len(Trim(T1(4).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Dirección"

        If T1(4).Enabled Then
            T1_GotFocus 4
            T1(4).SetFocus
        End If
        
    ElseIf Len(Trim(T1(5).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Dirigirse con"

        If T1(5).Enabled Then
            T1_GotFocus 5
            T1(5).SetFocus
        End If
        
    ElseIf Len(Trim(T1(6).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Telefono(s)"

        If T1(6).Enabled Then
            T1_GotFocus 6
            T1(6).SetFocus
        End If
        
    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cliente"
        Combo1(0).SetFocus
        
    ElseIf (Len(Trim(Combo1(1).Text)) <= 0) Or (LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Actividad"
        Combo1(1).SetFocus
        
        '***********************************************************************************************************
        
        ''    ElseIf (Len(Trim(T1(9).Text)) <= 0 Or T1(9).Text = 0) And Len(Trim(T1(7).Text)) <= 0 Then
        ''        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        ''        If T1(7).Enabled Then
        ''            T1_GotFocus 7
        ''            T1(7).SetFocus
        ''        End If
        '    ElseIf (Len(Trim(T1(9).Text)) <= 0 Or T1(9).Text = 0) And (Len(Trim(T1(7).Text)) > 0 And Trim(T1(7).Text) = 0) Then
        '        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        '        If T1(7).Enabled Then
        '            T1_GotFocus 7
        '            T1(7).SetFocus
        '        End If
    
        '***********************************************************************************************************

        ''    ElseIf (Len(Trim(T1(9).Text)) <= 0 Or T1(9).Text = 0) And Len(Trim(T1(8).Text)) <= 0 Then
        ''        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        ''        If T1(8).Enabled Then
        ''            T1_GotFocus 8
        ''            T1(8).SetFocus
        ''        End If
        '    ElseIf (Len(Trim(T1(9).Text)) <= 0 Or T1(9).Text = 0) And (Len(Trim(T1(8).Text)) > 0 And Trim(T1(8).Text) = 0) Then
        '        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        '        If T1(8).Enabled Then
        '            T1_GotFocus 8
        '            T1(8).SetFocus
        '        End If
        
        '***********************************************************************************************************
        
        ''    ElseIf (Len(Trim(T1(7).Text)) <= 0 Or T1(7).Text = 0) And Len(Trim(T1(9).Text)) <= 0 Then
        ''        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        ''        If T1(9).Enabled Then
        ''            T1_GotFocus 9
        ''            T1(9).SetFocus
        ''        End If
        '    ElseIf ((Len(Trim(T1(7).Text)) <= 0 Or T1(7).Text = 0) Or (Len(Trim(T1(8).Text)) <= 0 Or T1(8).Text = 0)) And (Len(Trim(T1(9).Text)) > 0 And Trim(T1(9).Text) = 0) Then
        '        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad sastre"
        '        If T1(9).Enabled Then
        '            T1_GotFocus 9
        '            T1(9).SetFocus
        '        End If
        
        '***********************************************************************************************************
        
    ElseIf (Len(Trim(Combo1(5).Text)) > 0) And (LCase(Trim(Combo1(5).Text)) <> "sin definir") And Len(Trim(T1(10).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(10).Enabled Then
            T1_GotFocus 10
            T1(10).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(5).Text)) > 0) And (LCase(Trim(Combo1(5).Text)) = "sin definir") And (Len(Trim(T1(10).Text)) > 0 And Trim(T1(10).Text) <> 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Material sastre"
        Combo1(5).SetFocus
    ElseIf (Len(Trim(Combo1(5).Text)) > 0) And (LCase(Trim(Combo1(5).Text)) <> "sin definir") And (Len(Trim(T1(10).Text)) > 0 And Trim(T1(10).Text) = 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(10).Enabled Then
            T1_GotFocus 10
            T1(10).SetFocus
        End If
        
        '***********************************************************************************************************
        
    ElseIf (Len(Trim(Combo1(6).Text)) > 0) And (LCase(Trim(Combo1(6).Text)) <> "sin definir") And Len(Trim(T1(11).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(11).Enabled Then
            T1_GotFocus 11
            T1(11).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(6).Text)) > 0) And (LCase(Trim(Combo1(6).Text)) = "sin definir") And (Len(Trim(T1(11).Text)) > 0 And Trim(T1(11).Text) <> 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Material sastre"
        Combo1(6).SetFocus
    ElseIf (Len(Trim(Combo1(6).Text)) > 0) And (LCase(Trim(Combo1(6).Text)) <> "sin definir") And (Len(Trim(T1(11).Text)) > 0 And Trim(T1(11).Text) = 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(11).Enabled Then
            T1_GotFocus 11
            T1(11).SetFocus
        End If
        
        '***********************************************************************************************************
        
    ElseIf (Len(Trim(Combo1(7).Text)) > 0) And (LCase(Trim(Combo1(7).Text)) <> "sin definir") And Len(Trim(T1(12).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(12).Enabled Then
            T1_GotFocus 12
            T1(12).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(7).Text)) > 0) And (LCase(Trim(Combo1(7).Text)) = "sin definir") And (Len(Trim(T1(12).Text)) > 0 And Trim(T1(12).Text) <> 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Material sastre"
        Combo1(7).SetFocus
    ElseIf (Len(Trim(Combo1(7).Text)) > 0) And (LCase(Trim(Combo1(7).Text)) <> "sin definir") And (Len(Trim(T1(12).Text)) > 0 And Trim(T1(12).Text) = 0) Then
        xMsjValidacion = "Información Requerida en la solicitud: " & Chr(10) & Chr(10) & "Cantidad material"

        If T1(12).Enabled Then
            T1_GotFocus 12
            T1(12).SetFocus
        End If
        
        '***********************************************************************************************************
        
        'Evita la duplicidad de un registro
    
        '    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(0).Text) Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
        '    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(0).Text) Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

'Private Function ExistenciaReg(pArticuloId As Integer, pCveArticulo As String) As Boolean
'    If CompruebaError Then
'        On Error GoTo EtiquetaError
'    End If
'
'    Error = False
'    Call usersesion.Consulta("Execute VerificarExistenciaArticulo " & pArticuloId & ",'" & pCveArticulo & "'", mi_conexion, mi_recordset, Error, False)
'
'    With mi_recordset
'        ExistenciaReg = IIf((Not .EOF), True, False)
'    End With
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    Exit Function
'EtiquetaError:
'    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de artículo"
'    Err.Clear
'    ExistenciaReg = False
'End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If vMenuSolicitudSastre = "Ventas" Then
        Error = False
        Call usersesion.Consulta("Execute ValidarSastresAsignados " & oListado.RegistroId, mi_conexion, mi_recordset, Error, False)
        
        If Not mi_recordset.EOF Then
            MsgBox "No puede modificar la solicitud de sastres, debido a que ya tiene sastre(s) asignado(s)", Box_Informacion, "Validación de asignación de sastre(s)"
            Controles1 False
        Else
            Controles1 True
        End If

    Else
        Controles1 True
    End If
    
    MuestraInformacionSolicitudSastre
    MuestraSastresAsignados
    vCajaNegra = True
    vSeleccionoIndistinto = False
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de eliminar la Solicitud de Sastre ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute EliminarSolicitudSastre " & oListado.RegistroId & ",'" & oListado.Usuario & "'"

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha eliminado la Solicitud de Sastre", Box_Informacion
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub MuestraInformacionSolicitudSastre()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Error = False
    Call usersesion.Consulta("Execute BuscarSolicitudSastre " & oListado.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            T1(0).Text = .Fields("SolicitudSastreId")      'SolicitudSastreId
            dt1.value = .Fields("FechaSolicitud")          'FechaSolicitud
            dt2.value = .Fields("FechaCita")               'FechaCita
            T1(1).Text = .Fields("HoraCita")               'HoraCita
            T1(2).Text = .Fields("NumPersonas")            'No Personas
            vClienteId = .Fields("ClienteId")              'ClienteId
            Combo1(0).Text = .Fields("NomCliente")         'NombreCliente
            T1(3).Text = .Fields("NoPedido")               'No Pedido
            vAgenteId = .Fields("AgenteId")                'AgenteId
            T1(20).Text = .Fields("NombreAgente")          'NombreAgente
            T1(4).Text = .Fields("Direccion")              'Direccion
            T1(5).Text = .Fields("DirigirseCon")           'DirigirseCon
            T1(6).Text = .Fields("Telefonos")              'Telefonos
            vActividadId = .Fields("TipoActividadId")      'TipoActividadId
            Combo1(1).Text = .Fields("NomActividad")       'NombreActividad
            
            vGenero1 = .Fields("GeneroId1")              'GeneroId1
            '            combo1(2).Text = .Fields("NomGenero1")         'NombreGenero1
            '            vTextoGenero1 = .Fields("NomGenero1")
            T1(7).Text = .Fields("CantidadGen1")           'CantidadGen1
            
            vGenero2 = .Fields("GeneroId2")              'GeneroId2
            '            combo1(3).Text = .Fields("NomGenero2")         'NombreGenero2
            '            vTextoGenero2 = .Fields("NomGenero2")
            T1(8).Text = .Fields("CantidadGen2")           'CantidadGen2
            
            vGenero3 = .Fields("GeneroId3")              'GeneroId3
            '            combo1(4).Text = .Fields("NomGenero3")         'NombreGenero3
            '            vTextoGenero3 = .Fields("NomGenero3")
            T1(9).Text = .Fields("CantidadGen3")           'CantidadGen3
            
            vMaterialId1 = .Fields("MaterialId1")          'MaterialId1
            Combo1(5).Text = .Fields("NomMaterial1")       'NombreMaterial1
            T1(10).Text = .Fields("CantidadMat1")          'CantidadMat1
            vMaterialId2 = .Fields("MaterialId2")          'MaterialId2
            Combo1(6).Text = .Fields("NomMaterial2")       'NombreMaterial2
            T1(11).Text = .Fields("CantidadMat2")          'CantidadMat2
            vMaterialId3 = .Fields("MaterialId3")          'MaterialId3
            Combo1(7).Text = .Fields("NomMaterial3")       'NombreMaterial3
            T1(12).Text = .Fields("CantidadMat3")          'CantidadMat3
            Check1(0).value = IIf(.Fields("DamaSaco") = "S", 1, 0)           'DamaSaco
            Check1(1).value = IIf(.Fields("DamaChaleco") = "S", 1, 0)        'DamaChaleco
            Check1(2).value = IIf(.Fields("DamaFalda") = "S", 1, 0)          'DamaFalda
            Check1(3).value = IIf(.Fields("DamaPantalon") = "S", 1, 0)       'DamaPantalon
            Check1(4).value = IIf(.Fields("DamaBlusa") = "S", 1, 0)          'DamaBlusa
            Check1(5).value = IIf(.Fields("DamaAbrigo") = "S", 1, 0)         'DamaAbrigo
            Check1(6).value = IIf(.Fields("DamaGabardina") = "S", 1, 0)      'DamaGabardina
            Check1(7).value = IIf(.Fields("DamaSweater") = "S", 1, 0)        'DamaSweater
            
            Check1(8).value = IIf(.Fields("DamaVestido") = "S", 1, 0)        'DamaVestido
            Check1(9).value = IIf(.Fields("DamaOtro1") = "S", 1, 0)          'DamaOtro1
            T1(13).Text = .Fields("DamaTextoOtro1")                          'DamaTextoOtro1
            Check1(10).value = IIf(.Fields("CaballeroSaco") = "S", 1, 0)     'CaballeroSaco
            Check1(11).value = IIf(.Fields("CaballeroCamisaCasual") = "S", 1, 0)   'CaballeroCamisaCasual
            Check1(12).value = IIf(.Fields("CaballeroCamisaVestir") = "S", 1, 0)        'CaballeroCamisaVestir
            Check1(13).value = IIf(.Fields("CaballeroCamisaOtro1") = "S", 1, 0)        'CaballeroCamisaOtro1
            T1(14).Text = .Fields("CaballeroCamisaTextoOtro1")                               'CaballeroCamisaTextoOtro1
            Check1(14).value = IIf(.Fields("CaballeroPantalonCasual") = "S", 1, 0)        'CaballeroPantalonCasual
            Check1(15).value = IIf(.Fields("CaballeroPantalonVestir") = "S", 1, 0)        'CaballeroPantalonVestir
            Check1(16).value = IIf(.Fields("CaballeroPantalonOtro1") = "S", 1, 0)        'CaballeroPantalonOtro1
            T1(15).Text = .Fields("CaballeroPantalonTextoOtro1")                               'CaballeroPantalonTextoOtro1
                        
            T1(19).Text = .Fields("Comentarios")                             'Comentarios

        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Muestra Informacion Solicitud Sastre"
    Err.Clear
End Sub

Private Sub MuestraSastresAsignados()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Error = False
    Call usersesion.Consulta("Execute ConsultaAsignacionSastres " & oListado.RegistroId, mi_conexion, mi_recordset, Error, False)
     
    With mi_recordset

        Do While Not .EOF
        
            'Verifica si el TextBox del Genero Indistinto tiene un número mayor a 0, si es así, se crea el GeneroId = 3 de Indistinto, _
            'de lo contrario se cargan en la matriz los GenerosIds correspondientes a Femenino ó Masculino
            
            If Len(Trim$(T1(9).Text)) > 0 Then                                  'Rogelio
                If T1(9).Text > 0 And vGenero3 = 3 Then
                    vGeneroId = 3
                    'vTipoGenero = "Indistinto"
                Else
                    vGeneroId = mi_recordset.Fields("GeneroId")
                    'vTipoGenero = mi_recordset.Fields("TipoGenero")
                End If

            Else
                vGeneroId = mi_recordset.Fields("GeneroId")
                'vTipoGenero = mi_recordset.Fields("TipoGenero")
            End If                                                              'Rogelio
                
            'Activa en la lista de sastres los elementos que fueron seleccionados anteriormente
            
            For xConta = 0 To lstsastres.ListCount - 1

                If lstsastres.ItemData(xConta) = .Fields("SastreId") Then
                    vNoItemcheck = False
                    lstsastres.Selected(xConta) = True
                    
                    'Acumula el total de sastres por tipo genero
                    
                    'aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, .Fields("GeneroId"), True)
                    aTotalxGenero = AcumulaTipoGeneroSastre(aTotalxGenero, vGeneroId, True)             'Rogelio

                    Exit For

                End If

            Next
            
            .MoveNext
        Loop

    End With

    vNoItemcheck = True
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Muestra asignación de sastres"
    Err.Clear
End Sub

Private Function AcumulaTipoGeneroSastre(pTotalxGenero() As TotalxGenero, _
                                         pGeneroId As Integer, _
                                         Optional pSumar As Boolean = True) As TotalxGenero()
    'Acumula el total de sastres por tipo genero
    
    Dim vEncontrado As Boolean
    
    vEncontrado = False
    
    If UBound(pTotalxGenero) = 0 Then
        nElementos = UBound(pTotalxGenero) + 1
        ReDim Preserve pTotalxGenero(nElementos)
                
        pTotalxGenero(nElementos).GeneroId = pGeneroId
        pTotalxGenero(nElementos).Total = 1
        vTotalSastresAsignados = vTotalSastresAsignados + 1
    Else

        For xConta = LBound(pTotalxGenero) + 1 To UBound(pTotalxGenero)

            If pTotalxGenero(xConta).GeneroId = pGeneroId Then
                vEncontrado = True
                
                If pSumar Then
                    pTotalxGenero(xConta).Total = pTotalxGenero(xConta).Total + 1
                    vTotalSastresAsignados = vTotalSastresAsignados + 1
                Else
                    pTotalxGenero(xConta).Total = pTotalxGenero(xConta).Total - 1
                    vTotalSastresAsignados = vTotalSastresAsignados - 1
                End If
                
                Exit For

            End If

        Next

        If vEncontrado = False Then
            nElementos = UBound(pTotalxGenero) + 1
            ReDim Preserve pTotalxGenero(nElementos)
    
            pTotalxGenero(nElementos).GeneroId = pGeneroId
            pTotalxGenero(nElementos).Total = 1
            vTotalSastresAsignados = vTotalSastresAsignados + 1
        End If
    End If

    AcumulaTipoGeneroSastre = pTotalxGenero
End Function

Private Sub LlenaSastres()

    Dim vsQuery As String

    Dim vnCont  As Integer
  
    vsQuery = "Exec ComboSastres"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    With lstsastres
        .Clear
        '  .AddItem ("TODOS")
        '  .ItemData(lstInstruccionesCuidado.NewIndex) = 0
  
        Do While Not mi_recordset.EOF
            .AddItem (mi_recordset.Fields("Descripcion"))
            .ItemData(lstsastres.NewIndex) = mi_recordset.Fields("CampoId")
            mi_recordset.MoveNext
        Loop

    End With
  
    Set mi_recordset = Nothing
End Sub
