VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_CLIENTESRECEPCION 
   BackColor       =   &H80000000&
   Caption         =   "CATALOGO DE CLIENTES MARKETING"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   11400
   Icon            =   "clientesrecepcion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "clientesrecepcion.frx":038A
   ScaleHeight     =   8550
   ScaleWidth      =   11400
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame7 
      Caption         =   "MATENIMIENTO"
      Height          =   735
      Left            =   840
      TabIndex        =   78
      Top             =   7440
      Visible         =   0   'False
      Width           =   11175
      Begin VB.TextBox Text41 
         Height          =   285
         Left            =   9240
         TabIndex        =   84
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text40 
         Height          =   285
         Left            =   7440
         TabIndex        =   83
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text39 
         Height          =   285
         Left            =   5760
         TabIndex        =   82
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text38 
         Height          =   285
         Left            =   3840
         TabIndex        =   81
         Top             =   360
         Width           =   1575
      End
      Begin VB.TextBox Text37 
         Height          =   285
         Left            =   2160
         TabIndex        =   80
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text36 
         Height          =   285
         Left            =   360
         TabIndex        =   79
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label22 
         Caption         =   "Fecha Cambio"
         Height          =   255
         Left            =   9240
         TabIndex        =   90
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label21 
         Caption         =   "Clave Usuari Cambio"
         Height          =   255
         Left            =   7440
         TabIndex        =   89
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label20 
         Caption         =   "Fecha Baja"
         Height          =   255
         Left            =   5880
         TabIndex        =   88
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label19 
         Caption         =   "Clave Usuario Baja"
         Height          =   255
         Left            =   3840
         TabIndex        =   87
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label67 
         Caption         =   "Fecha de Alta"
         Height          =   255
         Left            =   2160
         TabIndex        =   86
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label66 
         Caption         =   "Clave de Usuario"
         Height          =   255
         Left            =   360
         TabIndex        =   85
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   360
      Picture         =   "clientesrecepcion.frx":39803
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   77
      Top             =   2160
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   360
      Picture         =   "clientesrecepcion.frx":39C59
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   76
      Top             =   480
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "clientesrecepcion.frx":3A0F3
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   75
      Top             =   3720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Frame Frame6 
      Caption         =   "Datos del Pedido"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   6480
      TabIndex        =   50
      Top             =   3120
      Width           =   5175
      Begin VB.TextBox txtFCAnterior 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   2400
         TabIndex        =   56
         Top             =   3480
         Width           =   1815
      End
      Begin VB.TextBox txtConseguido 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   55
         Top             =   840
         Width           =   3255
      End
      Begin VB.ComboBox cmbResultado 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   960
         TabIndex        =   54
         Top             =   2640
         Width           =   735
      End
      Begin VB.ComboBox cmbAgente 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   1440
         TabIndex        =   53
         ToolTipText     =   "Selecciona el Agente de Ventas"
         Top             =   360
         Width           =   3255
      End
      Begin VB.TextBox txtUPersonas 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   3960
         TabIndex        =   52
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox txtPersonas 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   51
         Top             =   1320
         Width           =   735
      End
      Begin MSComCtl2.DTPicker DTPicker7 
         Height          =   255
         Left            =   3840
         TabIndex        =   57
         Top             =   4200
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   174915586
         CurrentDate     =   39239
      End
      Begin MSComCtl2.DTPicker DTPicker6 
         Height          =   255
         Left            =   120
         TabIndex        =   58
         Top             =   4200
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   174915584
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin MSComCtl2.DTPicker DTPicker5 
         Height          =   255
         Left            =   3720
         TabIndex        =   59
         Top             =   2280
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   174915585
         CurrentDate     =   36161
      End
      Begin MSComCtl2.DTPicker DTPicker4 
         Height          =   255
         Left            =   1200
         TabIndex        =   60
         Top             =   2280
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   -2147483648
         Format          =   174915585
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin MSComCtl2.DTPicker DTPicker8 
         Height          =   255
         Left            =   600
         TabIndex        =   61
         Top             =   3480
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   450
         _Version        =   393216
         Format          =   174915585
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel18 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A3FD
         TabIndex        =   62
         Top             =   360
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel19 
         Height          =   255
         Left            =   2400
         OleObjectBlob   =   "clientesrecepcion.frx":3A469
         TabIndex        =   63
         Top             =   3240
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel20 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "clientesrecepcion.frx":3A4FB
         TabIndex        =   64
         Top             =   3240
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel21 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A57B
         TabIndex        =   65
         Top             =   840
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel23 
         Height          =   495
         Left            =   2400
         OleObjectBlob   =   "clientesrecepcion.frx":3A5F7
         TabIndex        =   66
         Top             =   1320
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel22 
         Height          =   375
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A693
         TabIndex        =   67
         Top             =   1320
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel25 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A729
         TabIndex        =   68
         Top             =   2640
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel26 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "clientesrecepcion.frx":3A799
         TabIndex        =   69
         Top             =   2280
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel27 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A80F
         TabIndex        =   70
         Top             =   2280
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel24 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A889
         TabIndex        =   71
         Top             =   1800
         Width           =   1695
      End
      Begin ACTIVESKINLibCtl.SkinLabel Label23 
         Height          =   255
         Left            =   1800
         OleObjectBlob   =   "clientesrecepcion.frx":3A909
         TabIndex        =   72
         Top             =   2640
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel29 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3A969
         TabIndex        =   73
         Top             =   3840
         Width           =   2295
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel28 
         Height          =   255
         Left            =   3840
         OleObjectBlob   =   "clientesrecepcion.frx":3A9ED
         TabIndex        =   74
         Top             =   3840
         Width           =   1095
      End
      Begin VB.Line Line2 
         X1              =   120
         X2              =   3360
         Y1              =   2160
         Y2              =   2160
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Datos del Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   1080
      TabIndex        =   30
      Top             =   3120
      Width           =   5295
      Begin VB.TextBox txtCCuentas 
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   2040
         TabIndex        =   36
         Top             =   3480
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.TextBox txtComentarios 
         BackColor       =   &H80000004&
         Height          =   645
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   35
         Top             =   3840
         Width           =   4815
      End
      Begin VB.TextBox txtCCompras 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   34
         Top             =   840
         Width           =   3495
      End
      Begin VB.TextBox txtEmail 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   33
         Top             =   1800
         Width           =   3495
      End
      Begin VB.TextBox txtFax 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   32
         Top             =   1320
         Width           =   3495
      End
      Begin VB.TextBox txtTel 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   31
         Top             =   360
         Width           =   3495
      End
      Begin MSComCtl2.DTPicker DTPicker3 
         Height          =   375
         Left            =   2400
         TabIndex        =   37
         Top             =   3240
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         Format          =   174915585
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   375
         Left            =   2400
         TabIndex        =   38
         Top             =   2760
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         Format          =   174915585
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   2400
         TabIndex        =   39
         Top             =   2280
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   661
         _Version        =   393216
         Format          =   174915585
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3AA55
         TabIndex        =   40
         Top             =   360
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3AACD
         TabIndex        =   41
         Top             =   840
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   960
         OleObjectBlob   =   "clientesrecepcion.frx":3AB4D
         TabIndex        =   42
         Top             =   1320
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   960
         OleObjectBlob   =   "clientesrecepcion.frx":3ABB3
         TabIndex        =   43
         Top             =   1800
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3AC1D
         TabIndex        =   44
         Top             =   3480
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3ACA3
         TabIndex        =   45
         Top             =   2640
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel17 
         Height          =   255
         Left            =   2040
         OleObjectBlob   =   "clientesrecepcion.frx":3AD23
         TabIndex        =   46
         Top             =   3240
         Width           =   375
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel15 
         Height          =   255
         Left            =   2040
         OleObjectBlob   =   "clientesrecepcion.frx":3AD83
         TabIndex        =   47
         Top             =   2400
         Width           =   375
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel16 
         Height          =   255
         Left            =   2040
         OleObjectBlob   =   "clientesrecepcion.frx":3ADE3
         TabIndex        =   48
         Top             =   2880
         Width           =   375
      End
      Begin VB.Line Line1 
         X1              =   1800
         X2              =   1800
         Y1              =   2400
         Y2              =   3360
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Contacto Cuentas:"
         Height          =   255
         Index           =   1
         Left            =   3720
         TabIndex        =   49
         Top             =   2160
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdBusquedaClientes 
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
      Height          =   735
      Left            =   120
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3AE43
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   5400
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3B14D
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Modificar un Registro"
      Top             =   2040
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3B5A3
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Agregar un Registro"
      Top             =   390
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3BA3D
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Guardar un Registro"
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   120
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3BF04
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6960
      Width           =   855
   End
   Begin VB.Frame Frame4 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1080
      TabIndex        =   20
      Top             =   0
      Width           =   8175
      Begin VB.TextBox txtNombre 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   3000
         TabIndex        =   22
         Top             =   360
         Width           =   5055
      End
      Begin VB.TextBox txtNoCliente 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000002&
         Height          =   285
         Left            =   1320
         TabIndex        =   21
         Top             =   360
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "clientesrecepcion.frx":3C20E
         TabIndex        =   23
         Top             =   360
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   255
         Left            =   2280
         OleObjectBlob   =   "clientesrecepcion.frx":3C284
         TabIndex        =   24
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Dirección del Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   1080
      TabIndex        =   7
      Top             =   960
      Width           =   8175
      Begin VB.TextBox txtDel 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   13
         Top             =   1440
         Width           =   3375
      End
      Begin VB.TextBox txtEstado 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5640
         TabIndex        =   12
         Top             =   1440
         Width           =   2415
      End
      Begin VB.TextBox txtCP 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5640
         TabIndex        =   11
         Top             =   960
         Width           =   975
      End
      Begin VB.TextBox txtCol 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   10
         Top             =   960
         Width           =   3375
      End
      Begin VB.TextBox txtNoInte 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5640
         TabIndex        =   9
         Top             =   480
         Width           =   1455
      End
      Begin VB.TextBox txtDireccion 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   8
         Top             =   480
         Width           =   3375
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "clientesrecepcion.frx":3C2F0
         TabIndex        =   14
         Top             =   480
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   4920
         OleObjectBlob   =   "clientesrecepcion.frx":3C36C
         TabIndex        =   15
         Top             =   480
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "clientesrecepcion.frx":3C3DC
         TabIndex        =   16
         Top             =   960
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "clientesrecepcion.frx":3C44A
         TabIndex        =   17
         Top             =   1440
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   4920
         OleObjectBlob   =   "clientesrecepcion.frx":3C4C6
         TabIndex        =   18
         Top             =   960
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   4920
         OleObjectBlob   =   "clientesrecepcion.frx":3C52A
         TabIndex        =   19
         Top             =   1440
         Width           =   1335
      End
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   11400
      TabIndex        =   6
      Top             =   4200
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   1
      Left            =   10080
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3C596
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   0
      Left            =   9480
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3C9D8
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   2070
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   2
      Left            =   10680
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3CE1A
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   3
      Left            =   11280
      MousePointer    =   99  'Custom
      Picture         =   "clientesrecepcion.frx":3D25C
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   2070
      Width           =   495
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H80000000&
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
      Left            =   10200
      TabIndex        =   1
      Top             =   2760
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox Text13 
      Height          =   285
      Left            =   9600
      TabIndex        =   0
      Text            =   "Text13"
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   480
      Top             =   9480
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   11400
      OleObjectBlob   =   "clientesrecepcion.frx":3D69E
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   91
      Top             =   8280
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "28/01/2018"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   14473
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "11:18 a.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   0
      TabIndex        =   93
      Top             =   1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Image Image7 
      Height          =   1035
      Left            =   9480
      Picture         =   "clientesrecepcion.frx":3D8D2
      Stretch         =   -1  'True
      Top             =   600
      Width           =   2265
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   375
      Left            =   120
      TabIndex        =   92
      Top             =   1560
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "CATALOGO_CLIENTESRECEPCION"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_comando         As Command

'ist081009 Dim mi_conexion As Connection
'ist081009 Dim mi_recordset As Recordset
Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Private NameConecction As String

Dim Query              As String

Dim Editotext          As Integer

Private Sub cmdAgregar_Click()

    Dim ElRecordset As String
 
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        '  txtNoCliente.Text = " "
        MsgBox ("****  Favor de verificar que el cliente no exista en la base de datos y                                                 evitar duplicidad ****"), vbExclamation, "ADVERTENCIA"

        Dim fBCliente As BCliente

        Set fBCliente = New BCliente
        'llama la pantalla del busqueda avanzada
      
        Call fBCliente.Cargar(NameConecction)
        '        Añadir nuevo registro
        '        Consulta que selecciona el ultimo No. de cliente &
        '         y le suma uno para el nuevo numero

        If NameConecction = "NO" Then
            
            Set mi_recordset = New ADODB.Recordset
            'ist081009
            '            Query = "SELECT MAX(NumCliente)+1 AS MAXIMO FROM TClientes"
            '
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenForwardOnly
            '                .LockType = adLockReadOnly
            '                .Source = Query
            '            End With
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta35", mi_conexion, mi_recordset, False, False)
        
            txtNoCliente = mi_recordset("MAXIMO").value
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Se cambiar de nombre este botón y la imagen
            cmdAgregar.Caption = "Cancelar"
            cmdAgregar.Picture = Picture3.Picture
            cmdAgregar.ToolTipText = "Cancelar"
            'Cambiar las propiedades de los controles
             
            HabilitaControles
            cmdModificar.Enabled = False
            cmdBusquedaClientes.Enabled = False
            CmdCerrar.Enabled = False
            cmdControles(0).Enabled = False
            cmdControles(1).Enabled = False
            cmdControles(2).Enabled = False
            cmdControles(3).Enabled = False
            CmdGuardar.Enabled = True
                 
            LlenaCmbAgente
                
            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtCCompras.Text = ""
            txtEmail.Text = ""
            txtConseguido = ""
            cmbAgente.Text = ""
            txtPersonas.Text = 0
            txtUPersonas.Text = 0
        Else
            
            'Todo para hacer la busqueda
            '   Check1.Value = 1
            '    Text1.SetFocus
            
        End If
          
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"

        '    cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False

        'Cambiar las propiedades de los controles
    
        '  txtNoCliente.Text = ""
        txtNombre.Enabled = False
        txtNoCliente.Enabled = True
        txtDireccion.Enabled = False
        txtNoInte.Enabled = False
        txtCol.Enabled = False
        txtCP.Enabled = False
        txtDel.Enabled = False
        txtEstado.Enabled = False
        txtTel.Enabled = False
        txtFax.Enabled = False
        txtCCuentas.Enabled = False
        txtCCompras.Enabled = False
        txtEmail.Enabled = False
        txtConseguido.Enabled = False
        DTPicker1.Enabled = False
        DTPicker2.Enabled = False
        DTPicker3.Enabled = False
        txtComentarios.Enabled = False
        txtPersonas.Enabled = False
        txtUPersonas.Enabled = False
        DTPicker4.Enabled = False
        DTPicker5.Enabled = False
        DTPicker6.Enabled = False
        DTPicker7.Enabled = False
        cmbResultado.Enabled = False
        cmdBusquedaClientes.Enabled = True
    
        OcultarControles
  
        '  OcultarControlesS
        cmdModificar.Enabled = True
        CmdGuardar.Enabled = False
        '  cmdInforme.Enabled = True
        CmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
        txtNombre.Text = ""
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtEmail.Text = ""
        cmbAgente.Text = ""
        txtPersonas.Text = 0
        txtUPersonas.Text = 0
        txtConseguido.Text = ""
        cmbAgente.Clear
                     
        LlenaCmbAgente
 
        'Consulta para traer a los clientes de la bd existentes
        Set mi_recordset = New ADODB.Recordset

        On Error Resume Next

        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras, C.llamada1, C.llamada2, C.llamada3, C.FInicial, C.FFinal, C.NoPersonas, C.NoUniformesPersona, C.FPresentacion, C.Resultado, C.NumAgente, C.FCAnterior, C.FCotizacion, C.FBaja, C.CUBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE A.NumAgente=C.NumAgente Order By C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta36", mi_conexion, mi_recordset, False, False)
        
        'Si hay registros
        If mi_recordset.RecordCount > 0 Then
            'Entra a los procedimiento
        
            llenados
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        
        End If
    End If

End Sub

'Private Sub cmdEliminar_Click()
'
'    If txtNoCliente.Text = "" Then
'        MsgBox "Introduce un numero de Cliente a dar de baja", vbExclamation + vbOKOnly
'        txtNoCliente.SetFocus
'    Else
'        'Consulta para saber si el cliente no esta dado de baja
'        Set mi_recordset = New ADODB.Recordset
'
'        query = "SELECT NumCliente, Observaciones" & _
'        " FROM TClientes" & _
'        " WHERE NumCliente = " & txtNoCliente.Text & "" & _
'        "AND FBaja= '01/01/1999'"
'        mi_recordset.ActiveConnection = mi_conexion
'        mi_recordset.CursorLocation = adUseClient
'        mi_recordset.CursorType = adOpenForwardOnly
'        mi_recordset.LockType = adLockReadOnly
'        mi_recordset.Source = query
'        mi_recordset.Open Options:=adCmdText
'
'
'        'Si no esta no esta dado de baja
'        If Not mi_recordset.EOF Then
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'
'            If MsgBox("¿Esta seguro que desea dar de baja al Cliente?" & vbCrLf & _
'               "", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'
'                'motivos por los cuales quiere dar de baja al cliente
'                Dim motivos As String
'                Dim Salte As Integer, Registro As Integer
'
'                Do
'                    motivos = InputBox("¿Cual es el motivo para dar de baja el cliente?", "Uniformes Altima")
'
'                     If StrPtr(motivos) = 0 Then
'                         Salte = 0
'                         'MsgBox "Ud. presiono Cancelar"
'                     Else
'                         If Len(motivos) > 1 Then
'                           Salte = 1
'                         ElseIf Len(motivos) <= 1 Then
'                            Salte = 2
'                         End If
'                     End If
'
'                Loop Until Salte = 0 Or Salte = 1
'
'                If Trim(motivos) = "" Then
'                    MsgBox "Se ha cancelado la acción.", vbExclamation, "Uniformes Altima"
'                Else
'
'                    Text36.Text = "Marketing"
'                    Text39 = Date & " " & Time
'
'                    ' On Error Resume Next
'                    query = "UPDATE TClientes" & _
'                     " SET FBaja='" & Date & " " & Time & "'" & _
'                     ", Observaciones='" & motivos & "'" & _
'                     ", CUBaja='Marketing'" & _
'                     " WHERE NumCliente = " & txtNoCliente.Text & ""
'
'                     mi_conexion.Execute query, Registro, adCmdText
'
'                    If Registro > 0 Then
'                        MsgBox "El cliente: " & txtNombre & " fue dado de baja correctamente", vbInformation, "Uniformes Altima"
'                    End If
'
'                End If
'          End If
'
'        Else
'
'            MsgBox "El cliente ya fue DADO DE BAJA por el siguiente motivo:" & vbCrLf & vbCrLf & _
'            txtComentarios, vbInformation + vbOKOnly
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'        End If
'    End If
'
'End Sub

Private Sub cmdModificar_Click()
    
    If Editotext = 1 Then
        If cmdBusquedaClientes.Enabled = True Then
            MsgBox ("Aprieta el boton Busqueda Avanzada"), vbCritical, "Uniformes Altima"

            Exit Sub

        Else
        End If
    End If
    
    'Si el botón de Modificar no dice Cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        'Cambiar el nombre del boton e imagen
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        'Cambiar propiedades de los controles
        cmdAgregar.Enabled = False
        CmdCerrar.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        cmdBusquedaClientes.Enabled = False
        HabilitaControles
        cmbAgente.Locked = True
        CmdGuardar.Enabled = True
        txtNombre.SelLength = Len(txtNombre.Text)
        txtNombre.SetFocus
              
        'En otro caso si el botón de Modificar esta editable
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia el nombre del boton e imagen
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un registro"
        Editotext = 0
        'Cambiar propiedades de los controles
        InhabilitaControles
        cmdBusquedaClientes.Enabled = True
        OcultarControles
        ' OcultarControlesS
        '     cmdAgregar.Enabled = True
        cmdModificar.Enabled = True
        CmdGuardar.Enabled = False
        CmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
     
        LlenaCmbAgente
     
        txtNombre.Text = ""
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtEmail.Text = ""
        cmbAgente.Text = ""
        txtPersonas.Text = 0
        txtUPersonas.Text = 0
        'cmbAgente.Clear
   
        'se vueve a realizar la consulta para buscar a algun cliente
        Set mi_recordset = New ADODB.Recordset
        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
        '            ", C.Calle, C.Interior, C.CodigoPostal" & _
        '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
        '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
        '            ", C.llamada1, C.llamada2, C.llamada3, C.NoPersonas, C.NoUniformesPersona, C.FCAnterior, C.FCotizacion " & _
        '            ", C.FInicial, C.FFinal,C.NumAgente,C.Conseguido, C.FPresentacion, C.Resultado, C.FBaja, C.CUBaja, C.FReactivacion, A.NombreAgente" & _
        '            "  FROM TAgentes as A, TClientes as C" & _
        '            "  WHERE A.NumAgente=C.NumAgente" & _
        '            "  ORDER BY C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta37", mi_conexion, mi_recordset, False, False)
                
        'Entra a los procedimiento
     
        If mi_recordset.RecordCount > 0 Then
            llenados
            mi_recordset.Close
            Set mi_recordset = Nothing
      
        End If
    End If

End Sub

Private Sub cmdGuardar_Click()

    'Set mi_recordset = New Recordset
    Dim i As Integer
  
    'Consulta para saber si el status no es cancelado
    Set mi_recordset = New ADODB.Recordset
    'ist081009
    '     With mi_recordset
    '           .ActiveConnection = mi_conexion
    '           .CursorLocation = adUseClient
    '           .CursorType = adOpenForwardOnly
    '           .LockType = adLockReadOnly
    '           .Source = "SELECT FBaja, Observaciones" & _
    '           " FROM TClientes" & _
    '           " WHERE NumCliente=" & txtNoCliente & ""
    '           .Open Options:=adCmdText
    '     End With
     
    Call usersesion.Consulta("Execute Consulta38 " & txtNoCliente, mi_conexion, mi_recordset, False, False)

    Set Label27.DataSource = mi_recordset
    Label27.DataField = "FBaja"
    Label27 = Label27

    If Label27 = "" Or Label27 = "01/01/1999" Then
        ' ************* Datos obligatorios ***************

        If txtNombre.Text = "" Then
            MsgBox "Proporcione El Nombre del Cliente", vbInformation + vbOKOnly
            txtNombre.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
        
        ElseIf txtDireccion.Text = "" Then
            MsgBox "Proporcione la Calle", vbInformation + vbOKOnly
            txtDireccion.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtCol.Text = "" Then
            MsgBox "Proporcione la Colonia", vbInformation + vbOKOnly
            txtCol.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtDel.Text = "" Then
            MsgBox "Proporcione la Delegacion o Municipio", vbInformation + vbOKOnly
            txtDel.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtEstado.Text = "" Then
            MsgBox "Proporcione el Estado", vbInformation + vbOKOnly
            txtEstado.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtTel.Text = "" Then
            MsgBox "Proporcione el Telefono del Cliente", vbInformation + vbOKOnly
            txtTel.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf cmbAgente.Text = "" Then
            MsgBox "Seleccione un Agente de Ventas", vbInformation + vbOKOnly
            cmbAgente.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtCCompras.Text = "" Then
            MsgBox "Proporcione La Persona en Contacto", vbInformation + vbOKOnly
            txtCCompras.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub

            ' *********************************************************************

        End If

        'llenado de los datos que quedan vacios

        If txtNoInte.Text = "" Then
            txtNoInte.Text = "."
        End If
        
        If txtCP.Text = "" Then
            txtCP.Text = 0
        End If
        
        If txtFax.Text = "" Then
            txtFax.Text = "."
        End If
        
        If txtEmail.Text = "" Then
            txtEmail.Text = "@"
        End If
        
        If txtComentarios.Text = "" Then
            txtComentarios.Text = "."
        End If
        
        If txtCCompras.Text = "" Then
            txtCCompras.Text = "."
        End If
        
        If cmbAgente.Text = "" Then
            cmbAgente_Click
        End If
        
        If txtPersonas.Text = "" Then
            txtPersonas.Text = 0
        End If
        
        If txtUPersonas.Text = "" Then
            txtUPersonas.Text = 0
        End If
        
        If txtConseguido.Text = "" Then
            txtConseguido.Text = "."
        End If
        
        If Text13.Text = "" Then
            cmbAgente_Click
        End If
        
        If cmbResultado = "" Then
            cmbResultado.Text = "N"
        End If
   
        If Text36 = "" Then
            Text36.Text = "MARKETING"
        End If
   
        If Text40 = "" Then
            Text40 = "MARKETING"
        End If
       
        If Text41 = "" Then
            Text41.Text = "" & Date & "" & Time
        End If
        
        If DTPicker7 = "" Then
            DTPicker7 = "" & Time
        End If
        
        If Text2 = "" Then
            Text2.Text = "01/01/1999"
        End If
        
        If Text39 = "" Then
            Text39.Text = "01/01/1999"
        End If
             
        If Text3 = "" Then
            Text3.Text = "01/01/1999"
        End If

        Dim fpresenta As String
        
        If DTPicker6 > Date Then
            fpresenta = DTPicker6
        Else
            fpresenta = "01/01/1999"
        End If
        
        '  DTPicker1 = Date
        Text37 = Date & " " & Time  ' FORMATO DE LA FEHCA DE ALTA
    
        'Si el botón agregar esta editable
        If cmdAgregar.Enabled = True Then

            Dim registro As Integer

            '       Set mi_comando = New ADODB.Command
            '
            '     '  On Error Resume Next
            '         query = "INSERT INTO TClientes (NumCliente" & _
            '        ", NomCliente, Calle, Interior, Colonia" & _
            '        ", CodigoPostal, DelMpio, Estado, Telefono" & _
            '        ", Contacto, CCompras, Fax, Email, llamada1" & _
            '        ", Observaciones, NumAgente, NoPersonas, NoUniformesPersona" & _
            '        ", Resultado, FAlta, FCambios, Conseguido" & _
            '        ", CUAlta, FCAnterior, FCotizacion, CUCambio, hora" & _
            '        ", FInicial, FFinal, FBaja, FReactivacion, FPresentacion)" & _
            '        " VALUES(" & txtNoCliente.Text & "" & _
            '        ",'" & txtNombre.Text & "','" & txtDireccion.Text & "','" & txtNoInte.Text & "','" & txtCol.Text & "'" & _
            '        ",'" & txtCP.Text & "','" & txtDel.Text & "', '" & txtEstado.Text & "','" & txtTel.Text & "'" & _
            '        ",'" & txtCCompras.Text & "','" & txtCCompras.Text & "','" & txtFax.Text & "','" & txtEmail & "','" & DTPicker1 & "'" & _
            '        ",'" & txtComentarios.Text & "'," & Text13 & "," & txtPersonas & "," & txtUPersonas & "" & _
            '        ",'" & cmbResultado & "','" & Text37 & "','" & Text41 & "','" & txtConseguido & "'" & _
            '        ",'" & Text36 & "','" & Text2 & "','" & Text2 & "','" & Text40 & "','" & DTPicker7 & "'" & _
            '        ",'" & DTPicker4 & "','" & DTPicker5 & "','" & Text39 & "','" & Text3 & "','" & fpresenta & "')"
            '        mi_comando.ActiveConnection = mi_conexion
            '        mi_comando.CommandText = query
            '        mi_comando.CommandType = adCmdText
            '        mi_comando.Execute Registro
            '
            '        'Se agrega una razon social ficticia y una razon 99
            '        query = "INSERT INTO TClientesFac(NumCliente" & _
            '        ", NoRazonSocial, RazSocial, RFC, Calle1" & _
            '        ", Interior1, Colonia1, CodigoPostal1" & _
            '        ", DelMpio1, Estado1)" & _
            '        " VALUES (" & txtNoCliente.Text & ",1,'.','.'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "','" & txtEstado.Text & "')"
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute Registro
            '
            '        query = "INSERT INTO TClientesFac(NumCliente" & _
            '        ", NoRazonSocial, RazSocial, RFC, Calle1" & _
            '        ", Interior1, Colonia1, CodigoPostal1" & _
            '        ", DelMpio1, Estado1)" & _
            '        " VALUES (" & txtNoCliente.Text & ",99" & _
            '        ",'Sin Razon Social','.','.','.','.',0" & _
            '        ",'.','.')"
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute Registro
            '
            '        'Se agrega un sucursal ficticia
            '        query = "INSERT INTO TClientesSuc(NumCliente, NoSucursal" & _
            '        ", Sucursal, CalleS, InteriorS, ColoniaS" & _
            '        ", CodigoPS, DelMpioS, EstadoS, TelefonoS" & _
            '        ", FaxS, ContactoS)" & _
            '        " VALUES (" & txtNoCliente.Text & ",1,'.'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "', '" & txtEstado.Text & "'" & _
            '        ",'" & txtTel.Text & "','" & txtFax.Text & "'" & _
            '        ", '" & txtCCompras.Text & "')"
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute Registro
            '
            '    MsgBox ("**** El Registro se Guardo Satifactoriamente ****")
    
        Else
            
            'Comando para actualizar un registro
            Set mi_comando = New ADODB.Command
        
            '         query = "Update TClientes" & _
            '         "  SET NomCliente ='" & txtNombre.Text & "'" & _
            '         ", Calle='" & txtDireccion.Text & "'" & _
            '         ", Interior='" & txtNoInte.Text & "'" & _
            '         ", Colonia='" & txtCol.Text & "'" & _
            '         ", CodigoPostal='" & txtCP.Text & "'" & _
            '         ", DelMpio='" & txtDel.Text & "'" & _
            '         ", Estado='" & txtEstado.Text & "'" & _
            '         ", Telefono='" & txtTel.Text & "'" & _
            '         ", CCompras='" & txtCCompras.Text & "'" & _
            '         ", Fax='" & txtFax.Text & "'" & _
            '         ", Email='" & txtEmail.Text & "'" & _
            '         ", NumAgente= " & Text13.Text & "" & _
            '         ", llamada1='" & DTPicker1 & "', llamada2='" & DTPicker2 & "', llamada3='" & DTPicker3 & "'" & _
            '         ", Observaciones='" & txtComentarios & "'" & _
            '         ", NoPersonas=" & txtPersonas & ",Conseguido= '" & txtConseguido & "', CUCambio= '" & Text40.Text & "'" & _
            '         ", NoUniformesPersona=" & txtUPersonas & "" & _
            '         ", FCambios= '" & Date & " " & Time & "'" & _
            '         ", FInicial='" & DTPicker4 & "', FFinal='" & DTPicker5 & "', FPresentacion='" & DTPicker6 & "', hora='" & DTPicker7 & "'" & _
            '         ", Resultado='" & cmbResultado.Text & "'" & _
            '         "  WHERE NumCliente =" & txtNoCliente & ""
            'ist081009
            '         Query = "Update TClientes" & _
            '         "  SET llamada1='" & DTPicker1 & "', llamada2='" & DTPicker2 & "', llamada3='" & DTPicker3 & "'" & _
            '         ", Observaciones='" & txtComentarios & "'" & _
            '         ", NoPersonas=" & txtPersonas & ",Conseguido= '" & txtConseguido & "', CUCambio= '" & Text40.Text & "'" & _
            '         ", NoUniformesPersona=" & txtUPersonas & "" & _
            '         ", FCambios= '" & Date & " " & Time & "'" & _
            '         ", FInicial='" & DTPicker4 & "', FFinal='" & DTPicker5 & "', FPresentacion='" & DTPicker6 & "', hora='" & DTPicker7 & "'" & _
            '         ", Resultado='" & cmbResultado.Text & "'" & _
            '         "  WHERE NumCliente =" & txtNoCliente & ""
         
            Query = "Execute Actualizar16 "
            Query = Query & "" & txtNoCliente & ","
            Query = Query & "'" & Format(DTPicker1, "dd/mm/yyyy") & "',"
            Query = Query & "'" & Format(DTPicker2, "dd/mm/yyyy") & "',"
            Query = Query & "'" & Format(DTPicker3, "dd/mm/yyyy") & "',"
            Query = Query & "'" & txtComentarios & "',"
            Query = Query & "" & txtPersonas & ","
            Query = Query & "'" & txtConseguido & "',"
            Query = Query & "'" & Text40.Text & "',"
            Query = Query & "" & txtUPersonas & ","
            Query = Query & "'" & Date & " " & Time & "',"
            Query = Query & "'" & Format(DTPicker4, "dd/mm/yyyy") & "',"
            Query = Query & "'" & Format(DTPicker5, "dd/mm/yyyy") & "',"
            Query = Query & "'" & Format(DTPicker6, "dd/mm/yyyy") & "',"
            Query = Query & "'" & Format(DTPicker7, "hh:mm:ss") & "',"
            Query = Query & "'" & cmbResultado.Text & "'"
         
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            If registro > 0 Then
                MsgBox "**** Se Actualizaron los datos ****", vbInformation + vbOKOnly
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
         
                'Cambiar las propiedades de los controles
                txtNombre.Text = ""
                txtDireccion.Text = ""
                txtNoInte.Text = ""
                txtCol.Text = ""
                txtCP.Text = 0
                txtDel.Text = ""
                txtEstado.Text = ""
                txtTel.Text = ""
                txtFax.Text = ""
                txtCCuentas.Text = ""
                txtCCompras.Text = ""
                txtEmail.Text = ""
                txtConseguido = ""
                cmbAgente.Text = ""
                txtPersonas.Text = 0
                txtUPersonas.Text = 0
              
                'Consulta para traer a los clientes de la bd existentes
                Set mi_recordset = New ADODB.Recordset
        
                'ist091009
                '        With mi_recordset
                '            .ActiveConnection = mi_conexion
                '            .CursorLocation = adUseClient
                '            .CursorType = adOpenStatic
                '            .LockType = adLockOptimistic
                '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
                '            ", C.Calle, C.Interior, C.CodigoPostal, C.Colonia" & _
                '            ", C.DelMpio, C.Estado, C.Telefono, C.Observaciones" & _
                '            ", C.Fax, C.Email, C.Contacto, C.CCompras, C.NoPersonas, C.NoUniformesPersona,  C.NumAgente, C.FCAnterior, C.FCotizacion, C.CUCambio" & _
                '            ", C.FInicial, C.FFinal, C.Conseguido, C.Fcambios, C.llamada1, C.llamada2, C.llamada3, C.FPresentacion,C.Resultado" & _
                '            ", A.NombreAgente" & _
                '            " FROM TAgentes as A, TClientes as C" & _
                '            " WHERE A.NumAgente=C.NumAgente" & _
                '            " AND C.NumCliente=" & txtNoCliente.Text & "" & _
                '            " ORDER BY C.NumCliente"
                '            .Open Options:=adCmdText
                '        End With
        
                Call usersesion.Consulta("Execute Consulta38 " & txtNoCliente.Text, mi_conexion, mi_recordset, False, False)
        
                llenados
        
                mi_recordset.Close
                Set mi_recordset = Nothing
        
                'Cambiar las propiedades de los controles
                InhabilitaControles
                OcultarControles
                'OcultarControlesS
                cmdAgregar.Caption = "&Agregar"
                cmdModificar.Caption = "&Modificar"
                '            cmdAgregar.Enabled = True
                cmdModificar.Enabled = True
                'cmdInforme.Enabled = True
                CmdCerrar.Enabled = True
                cmdControles(0).Enabled = True
                cmdControles(1).Enabled = True
                cmdControles(2).Enabled = True
                cmdControles(3).Enabled = True
        
            End If

        End If

        InhabilitaControles
        OcultarControles
        'OcultarControlesS
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdModificar.Caption = "&Modificar"
        '    cmdAgregar.Enabled = True
        cmdModificar.Enabled = True
        CmdGuardar.Enabled = False
        CmdCerrar.Enabled = True
        cmdBusquedaClientes.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True

    Else
       
        MsgBox "El cliente fue dado de BAJA por el siguiete motivo:" & vbCrLf & vbCrLf & mi_recordset("Observaciones").value, vbInformation + vbOKOnly
              
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If MsgBox("¿Desea reactivar el Cliente?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                     
            'On Error Resume Next
            'ist091009
            '                     Query = "UPDATE TClientes" & _
            '                     " SET FBaja='01/01/1999'" & _
            '                     ", FReactivacion='" & Label27 & "'" & _
            '                     ", FCambios= '" & Date & " " & Time & "'" & _
            '                     ", Observaciones='.'" & _
            '                     " WHERE NumCliente = " & txtNoCliente & "" & _
            '                     " "
                     
            Query = "Execute Actualizar17 "
            Query = Query & "" & txtNoCliente & ","
            Query = Query & "'01/01/1999',"
            Query = Query & "'" & Label27 & "',"
            Query = Query & "'" & Date & " " & Time & "',"
            Query = Query & "'.'"
            '                     mi_conexion.Execute Query, registro, adCmdText
                     
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
            cmdGuardar_Click
        Else
   
            'Se cambia el nombre del boton e imagen
            cmdModificar.Caption = "&Modificar"
            cmdModificar.Picture = Picture2.Picture
            cmdModificar.ToolTipText = "Modificar un registro"
            Editotext = 0
            'Cambiar propiedades de los controles
            InhabilitaControles
            cmdBusquedaClientes.Enabled = True
            OcultarControles
            ' OcultarControlesS
            '     cmdAgregar.Enabled = True
            cmdModificar.Enabled = True
            CmdGuardar.Enabled = False
            CmdCerrar.Enabled = True
            cmdControles(0).Enabled = True
            cmdControles(1).Enabled = True
            cmdControles(2).Enabled = True
            cmdControles(3).Enabled = True
     
            LlenaCmbAgente
     
            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtCCompras.Text = ""
            txtEmail.Text = ""
            cmbAgente.Text = ""
            txtPersonas.Text = 0
            txtUPersonas.Text = 0
            'cmbAgente.Clear
   
            'se vueve a realizar la consulta para buscar a algun cliente
            Set mi_recordset = New ADODB.Recordset
        
            'ist091009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
            '            ", C.Calle, C.Interior, C.CodigoPostal" & _
            '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
            '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
            '            ", C.llamada1, C.llamada2, C.llamada3, C.NoPersonas, C.NoUniformesPersona, C.FCAnterior, C.FCotizacion " & _
            '            ", C.FInicial, C.FFinal,C.NumAgente,C.Conseguido, C.FPresentacion, C.Resultado, C.FBaja, C.CUBaja, C.FReactivacion, A.NombreAgente" & _
            '            "  FROM TAgentes as A, TClientes as C" & _
            '            "  WHERE A.NumAgente=C.NumAgente" & _
            '            "  ORDER BY C.NumCliente"
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta39", mi_conexion, mi_recordset, False, False)
                
            'Entra a los procedimiento
     
            If mi_recordset.RecordCount > 0 Then
                llenados
                mi_recordset.Close
                Set mi_recordset = Nothing
            End If

        End If
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Public Sub llenados()

    On Error Resume Next

    txtNoCliente = mi_recordset("NumCliente").value
    txtNombre = mi_recordset("NomCliente").value
    txtDireccion = mi_recordset("Calle").value
    txtNoInte = mi_recordset("Interior").value
    txtCol = mi_recordset("Colonia").value
    txtCP = mi_recordset("CodigoPostal").value
    txtDel = mi_recordset("DelMpio").value
    txtEstado = mi_recordset("Estado").value
    txtTel = mi_recordset("Telefono").value
    txtFax = mi_recordset("Fax").value
    txtCCuentas = mi_recordset("Contacto").value
    txtCCompras = mi_recordset("CCompras").value
    txtEmail = mi_recordset("Email").value
    txtComentarios = mi_recordset("Observaciones").value
    txtPersonas = mi_recordset("NoPersonas").value
    txtUPersonas = mi_recordset("NoUniformesPersona").value
    txtConseguido = mi_recordset("Conseguido").value
    txtFCAnterior = mi_recordset("FCAnterior").value
    DTPicker8 = mi_recordset("Fcotizacion").value
    cmbAgente = mi_recordset("NombreAgente").value
    cmbResultado = mi_recordset("Resultado").value
    DTPicker1 = mi_recordset("llamada1").value
    DTPicker2 = mi_recordset("llamada2").value
    DTPicker3 = mi_recordset("llamada3").value
    DTPicker4 = mi_recordset("FInicial").value
    DTPicker5 = mi_recordset("FFinal").value
    DTPicker6 = mi_recordset("FPresentacion").value
    DTPicker7 = mi_recordset("hora").value
    Text36 = mi_recordset("CUAlta").value
    Text37 = mi_recordset("FAlta").value
    Text40 = mi_recordset("CUCambio").value
    Text41 = mi_recordset("Fcambios").value
    
End Sub

Public Sub LlenaCmbAgente()

    'Procedimiento que llena el combo de los agentes
    With cmbAgente
        .Clear
        'Crear Recordset
        Set mi_recordset = New ADODB.Recordset
        
        'ist091009
        '        With mi_recordset   'Abrir Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NombreAgente" & _
        '            " FROM TAgentes" & _
        '            " ORDER BY NumAgente;"
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta40", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.cmbAgente.AddItem mi_recordset("NombreAgente").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close   'Cerrar Recordset
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub cmbAgente_Click()
    Set mi_recordset = New ADODB.Recordset
        
    'ist091009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT NumAgente" & _
    '            " FROM TAgentes" & _
    '            " WHERE NombreAgente='" & cmbAgente.Text & "'"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta41 '" & cmbAgente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "NumAgente"
    Text13.Text = Label14
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cmbResultado_Change()

    If cmbResultado.Text = "E" Then
        cmbResultado.ToolTipText = "en Espera"
        Label23 = "en Espera"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "G" Then
        cmbResultado.ToolTipText = "Ganado"
        Label23 = "Ganado"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "P" Then
        cmbResultado.ToolTipText = "Perdido"
        Label23 = "Perdido"
        Label23.Visible = True
    Else
        cmbResultado.ToolTipText = ""
        Label23 = ""
        Label23.Visible = False
    End If

End Sub

Private Sub cmbResultado_Click()
  
    If cmbResultado.Text = "E" Then
        cmbResultado.ToolTipText = "en Espera"
        Label23 = "en Espera"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "G" Then
        cmbResultado.ToolTipText = "Ganado"
        Label23 = "Ganado"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "P" Then
        cmbResultado.ToolTipText = "Perdido"
        Label23 = "Perdido"
        Label23.Visible = True
    Else
        cmbResultado.ToolTipText = ""
        Label23 = ""
        Label23.Visible = False
    End If

End Sub

Private Sub cmbResultado_Validate(Cancel As Boolean)

    If cmbResultado.Text = "E" Then
        Label23 = "en Espera"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "G" Then
        Label23 = "Ganado"
        Label23.Visible = True
    ElseIf cmbResultado.Text = "P" Then
        Label23 = "Perdido"
        Label23.Visible = True
    Else
        Label23 = ""
        Label23.Visible = False
    End If
    
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    Set mi_recordset = New ADODB.Recordset

    'ist091009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT DISTINCT(C.NumCliente), C.NomCliente, C.Conseguido, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente, C.llamada1, C.llamada2, C.llamada3, C.NoPersonas, C.NoUniformesPersona, C.FInicial, C.FFinal, C.FPresentacion, C.Resultado, C.FAlta, C.FCambios,C.FCanterior, C.FCotizacion,C.Hora, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE  C.NumAgente=A.NumAgente ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With

    Call usersesion.Consulta("Execute Consulta42", mi_conexion, mi_recordset, False, False)
    
    mi_recordset.Find "NumCliente=" & Trim(txtNoCliente.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case Button

        Case 0: mi_recordset.MoveFirst

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast

        Case 3: mi_recordset.MoveLast
    End Select

    cmbResultado = "E"
    DTPicker7 = "12:00:00 am"
    DTPicker6 = Date
    txtComentarios = ""
    DTPicker1 = Date
    DTPicker2 = Date
    DTPicker3 = Date
End Sub

Private Sub cmdBusquedaClientes_Click()
    'Muestra la pantalla la lista de clientes existentes en la bd
     
    If Editotext = 0 Then

        Dim fBCliente As BCliente

        Set fBCliente = New BCliente
        'llama la pantalla del busqueda avanzada
        NameConecction = "NO"

        Call fBCliente.Cargar(NameConecction)

        If NameConecction = "NO" Then

            'MsgBox "No tiene privilegios para poder Agregar a un cliente a la base de datos", vbCritical, "Uniformes ALtima"
            
        Else

            'Todo para hacer la busqueda
            '      Check1.Value = 1
            '     Text1.SetFocus

        End If

        '  LlenaCmbAgente

        'Consulta para traer a los clientes de la bd existentes
        Set mi_recordset = New ADODB.Recordset

        On Error Resume Next

        'ist091009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras, C.llamada1, C.llamada2, C.llamada3, C.FInicial, C.FFinal, C.NoPersonas, C.NoUniformesPersona, C.FPresentacion, C.Resultado C.NumAgente, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE A.NumAgente=C.NumAgente Order By C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta43", mi_conexion, mi_recordset, False, False)

        'Si hay registros
        If mi_recordset.RecordCount > 0 Then
            'Entra a los procedimiento

            llenados
    
            mi_recordset.Close
            Set mi_recordset = Nothing

        End If
       
    Else
    
        '///////////////////////////////////////////////////////////////////////////

        If txtNoCliente <> "" Then

            'Si la opcion Buscar X No. de cliente esta Activada
            '    If Option3.Value = True Then
            'Si el usuario introdujo un numero
            If IsNumeric(txtNoCliente) Then
            
                'Consulta para saber si Existe el Cliente
                Set mi_recordset = New ADODB.Recordset
            
                'ist091009
                '                With mi_recordset
                '                    .ActiveConnection = mi_conexion
                '                    .CursorLocation = adUseClient
                '                    .CursorType = adOpenStatic
                '                    .LockType = adLockOptimistic
                '                    .Source = "SELECT  C.NumCliente, C.NomCliente, C.Calle, C.Interior" & _
                '                    ", C.Colonia, C.CodigoPostal, C.DelMpio, C.Estado, C.Telefono" & _
                '                    ", C.Contacto, C.CCompras, C.Fax, C.Email, C.llamada1, C.llamada2" & _
                '                    ", C.llamada3, C.Observaciones,  C.NumAgente,  C.NoPersonas" & _
                '                    ", C.NoUniformesPersona, C.FAlta, C.FCotizacion, FCAnterior" & _
                '                    ", C.Resultado, C.FInicial, C.FFinal,C.Conseguido, C.Fcambios, C.Hora, C.FPresentacion, A.NombreAgente" & _
                '                    " FROM TAgentes as A, TClientes as C " & _
                '                    " WHERE A.NumAgente=C.NumAgente" & _
                '                    " AND C.NumCliente=" & txtNoCliente & ""
                '                     .Open Options:=adCmdText
                '
                '                End With
                
                Call usersesion.Consulta("Execute Consulta44 " & txtNoCliente, mi_conexion, mi_recordset, False, False)
                
                'Si no esta el registro
                If mi_recordset.BOF Then
                    MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                    '         Check1.Value = False
                    mi_recordset.Close
                Else
                    'si esta el registro, entra a los procedimiento
                 
                    llenados
                    '     Check1.Value = False
                    mi_recordset.Close
               
                    'Cambiar el nombre del boton e imagen
                    cmdModificar.Caption = "Cancelar"
                    cmdModificar.Picture = Picture3.Picture
                    cmdModificar.ToolTipText = "Cancelar"
                    'Cambiar propiedades de los controles
                    txtNoCliente.Enabled = False
                    cmdAgregar.Enabled = False
                    CmdCerrar.Enabled = False
                    cmdControles(0).Enabled = False
                    cmdControles(1).Enabled = False
                    cmdControles(2).Enabled = False
                    cmdControles(3).Enabled = False
                    cmdBusquedaClientes.Enabled = False
                    CmdGuardar.Enabled = True
                    HabilitaControles
                    
                    txtNombre.SelLength = Len(txtNombre.Text)
                    txtNombre.SetFocus
                          
                End If

            Else
                'el usuario no introdujo un valor numerico
                MsgBox "El  cliente debe ser numerico", vbCritical, "Error al realizar la busqueda"
                txtNoCliente = 1
        
                '    Check1.Value = False
            End If
        
        End If
      
        MsgBox "Introduce algún parametro de busqueda", vbInformation + vbOKOnly
    
    End If
     
End Sub

Private Sub cmdControles_Click(Index As Integer)
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then llenados
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    cmbResultado.Refresh
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
End Sub

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    
    Aplicar_skin Me
    
    'Establece la conexion con la bd
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    mi_conexion.ConnectionString = Cad_Conexion_DB
    mi_conexion.Open
      
    'Consulta para traer a los clientes de la bd existentes Cuando se Abra la pantalla
    LlenaCmbAgente
 
    Set mi_recordset = New ADODB.Recordset
    
    'ist091009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '      '  .Source = "SELECT  C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente, C.llamada1, C.llamada2, C.llamada3, C.Observaciones, C.NoPersonas, C.NoUniformesPersona, C.FInicial, C.FFinal, C.FPresentacion,C.Resultado, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE A.NumAgente=C.NumAgente Order By C.NumCliente"
    '    '    ", " &_
    '        .Source = "SELECT DISTINCT(C.NumCliente)" & _
    '        ",C.NomCliente, C.Calle, C.Interior " & _
    '        ",C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado " & _
    '        ",C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email" & _
    '        ",C.Contacto, C.NumAgente, C.llamada1, C.llamada2, C.llamada3, C.Conseguido " & _
    '        ",C.Observaciones, C.NoPersonas, C.NoUniformesPersona, C.FAlta, C.FCAnterior, C.FCotizacion " & _
    '        ",C.FInicial, C.FFinal, C.FPresentacion, C.Resultado, A.NombreAgente, C.Conseguido, C.CUBaja, C.FBaja, C.FReactivacion " & _
    '        " FROM TAgentes as A, TClientes as C" & _
    '        " WHERE C.NumCliente= C.NumCliente" & _
    '        " AND C.NumAgente=A.NumAgente" & _
    '        " ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta45", mi_conexion, mi_recordset, False, False)
    
    'Si hay registros
    If mi_recordset.RecordCount > 0 Then
        'Entra a los procedimientos
        llenados
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
    'llenar combo box de Resultado
    With cmbResultado
        .AddItem "E"
        .AddItem "P"
        .AddItem "G"
    End With
  
    ' inhabilitar opciones
    InhabilitaControles
    cmbResultado = ""
    txtConseguido.MaxLength = 30
    cmdBusquedaClientes.Enabled = True
    CmdGuardar.Enabled = False
    cmdAgregar.Enabled = False
    CmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_CLIENTESRECEPCION = Nothing
    Unload BUSQUEDA_CLIENTES
    Set BUSQUEDA_CLIENTES = Nothing
End Sub

Sub InhabilitaControles()
    txtNoCliente.Locked = False
    txtNombre.Locked = True
    txtDireccion.Locked = True
    txtNoInte.Locked = True
    txtCol.Locked = True
    txtCP.Locked = True
    txtDel.Locked = True
    txtEstado.Locked = True
    txtTel.Locked = True
    txtFax.Locked = True
    txtCCuentas.Locked = True
    txtCCompras.Locked = True
    txtEmail.Locked = True
    txtConseguido.Locked = True
    txtDel.Locked = True
    cmbAgente.Locked = True
    DTPicker1.Enabled = False
    DTPicker1.value = Date
    DTPicker2.Enabled = False
    DTPicker2.value = Date
    DTPicker3.Enabled = False
    DTPicker3.value = Date
    txtComentarios.Locked = True
    txtPersonas.Locked = True
    txtUPersonas.Locked = True
    txtFCAnterior.Locked = True
    DTPicker8.Enabled = False
    DTPicker4.Enabled = False
    DTPicker5.Enabled = False
    DTPicker6.Enabled = False
    DTPicker7.Enabled = False
    cmbResultado.Enabled = False
End Sub

Sub HabilitaControles()
    txtNombre.Locked = True
    txtDireccion.Locked = True
    txtNoInte.Locked = True
    txtCol.Locked = True
    txtCP.Locked = True
    txtDel.Locked = True
    txtEstado.Locked = True
    txtTel.Locked = True
    txtFax.Locked = True
    txtCCuentas.Locked = True
    txtCCompras.Locked = True
    txtEmail.Locked = True
    txtConseguido.Locked = False
    cmbAgente.Locked = False
    DTPicker1.Enabled = True
    DTPicker1.value = Date
    DTPicker2.Enabled = True
    DTPicker2.value = Date
    DTPicker3.Enabled = True
    DTPicker3.value = Date
    DTPicker4.Enabled = True
    DTPicker4.value = Date
    DTPicker5.Enabled = True
    DTPicker5.value = Date
    DTPicker6.Enabled = True
    DTPicker6.value = Date
    DTPicker7.Enabled = True
    txtComentarios.Locked = False
    txtPersonas.Locked = False
    txtUPersonas.Locked = False
    txtNoCliente.Locked = True
    cmbResultado.Enabled = True
    
End Sub

Private Sub cmbAgente_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmbResultado_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCCompras_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCCuentas_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCol_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtDireccion_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtFax_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtNoCliente_Validate(Cancel As Boolean)
    Editotext = 1
End Sub

Private Sub txtNoInte_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtPersonas_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtTel_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtUPersonas_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Public Sub campo1()

    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        cmdAgregar.Enabled = False
        CmdCerrar.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        cmdBusquedaClientes.Enabled = False
        CmdGuardar.Enabled = True
        HabilitaControles
        cmbAgente.Locked = True
        txtNombre.SelLength = Len(txtNombre.Text)
        '    txtNombre.SetFocus
  
        Dim fBCliente As BCliente

        Set fBCliente = New BCliente
        'llama la pantalla del busqueda avanzada
      
        Call fBCliente.Cargar1(NameConecction)

        If NameConecction = "NO" Then
                                 
        Else
     
        End If

        'En otro caso si el botón de Modificar esta editable
    
    ElseIf vbYes Then
        '    'Se cambia el nombre del boton e imagen
        '    cmdModificar.Caption = "&Modificar"
        '    cmdModificar.Picture = Picture2.Picture
        '    cmdModificar.ToolTipText = "Modificar un registro"
        '
        '    'Cambiar propiedades de los controles
        '     txtNombre.Enabled = False
        '     InhabilitaControles
        '
        '     OcultarControles
        '   ' OcultarControlesS
        '     cmbAgente.Enabled = False
        '     cmdAgregar.Enabled = True
        '     cmdModificar.Enabled = True
        '     cmdGuardar.Enabled = False
        '     cmdCerrar.Enabled = True
        '     cmdControles(0).Enabled = True
        '     cmdControles(1).Enabled = True
        '     cmdControles(2).Enabled = True
        '     cmdControles(3).Enabled = True
        '
        '     LlenaCmbAgente
        '
        '     txtNombre.Text = ""
        '     txtDireccion.Text = ""
        '     txtNoInte.Text = ""
        '     txtCol.Text = ""
        '     txtCP.Text = 0
        '     txtDel.Text = ""
        '     txtEstado.Text = ""
        '     txtTel.Text = ""
        '     txtFax.Text = ""
        '     txtCCuentas.Text = ""
        '     txtCCompras.Text = ""
        '     txtEmail.Text = ""
        '     cmbAgente.Text = ""
        '     txtPersonas.Text = 0
        '     txtUPersonas.Text = 0
        '     'cmbAgente.Clear
        '
        '     'se vueve a realizar la consulta para buscar a algun cliente
        '        Set mi_recordset = New ADODB.Recordset
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '                     .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
        '            ", C.Calle, C.Interior, C.CodigoPostal" & _
        '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
        '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
        '            ", C.llamada1, C.llamada2, C.llamada3, C.NoPersonas, C.NoUniformesPersona, C.FCAnterior, C.FCotizacion " & _
        '            ", C.FInicial, C.FFinal,C.NumAgente,C.Conseguido, C.FPresentacion, C.Resultado,C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente" & _
        '            "  FROM TAgentes as A, TClientes as C" & _
        '            "  WHERE A.NumAgente=C.NumAgente" & _
        '            "  ORDER BY C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        '
        '        'Entra a los procedimiento
        '
        '        If mi_recordset.RecordCount > 0 Then
        '           llenados
        '           mi_recordset.Close
        '        Set mi_recordset = Nothing
        '
        '        End If
    End If

End Sub

Public Sub MoverRegistro2()

    Set mi_recordset = New ADODB.Recordset

    'ist091009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT DISTINCT(C.NumCliente), C.NomCliente, C.Conseguido, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente, C.llamada1, C.llamada2, C.llamada3, C.NoPersonas, C.NoUniformesPersona, C.FInicial, C.FFinal, C.FPresentacion, C.Resultado, C.FAlta, C.FCambios,C.FCanterior, C.FCotizacion,C.Hora, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE  C.NumAgente=A.NumAgente ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With

    Call usersesion.Consulta("Execute Consulta46", mi_conexion, mi_recordset, False, False)

    mi_recordset.Find "NumCliente=" & Trim(txtNoCliente.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Dim registro As String

    Select Case registro

        Case 0: mi_recordset.MoveFirst

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast

        Case 3: mi_recordset.MoveLast
    End Select

    cmbResultado = "E"
    DTPicker7 = "12:00:00 am"
    DTPicker6 = Date
    txtComentarios = ""
    DTPicker1 = Date
    DTPicker2 = Date
    DTPicker3 = Date
End Sub

