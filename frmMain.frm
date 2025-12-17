VERSION 5.00
Begin VB.MDIForm frmMain 
   BackColor       =   &H80000000&
   Caption         =   "Uniformes Altima S.A. de C.V"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11880
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mi_comando As Command
Dim mi_conexion As Connection
Dim CAT As String
Dim objAccess As Access.Application

Private Sub MDIForm_Load()
CAT = frmMain.Caption & Space(40) & "La fecha de hoy es: " & Format(Date, "long Date") + Space(20)
Set mi_conexion = New ADODB.Connection

'mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"
'mi_conexion.Open

End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
' Siempre es recomendable asignar Nothing al formulario...
   Set frmMain = Nothing
End Sub

Private Sub submnuAgentes_Click()
CATALOGO_DE_AGENTES.Show
End Sub

Private Sub submnuClientes_Click()
CATALOGO_DE_CLIENTES.Show
End Sub

Private Sub submnuConcentrado_Click()
CONCENTRADO.Show
End Sub

Private Sub submnuConcentradoEsp_Click()
CONCENTRADOESP.Show
End Sub

Private Sub submnuForros_Click()
CATALOGO_DE_FORROS.Show
End Sub

Private Sub submnuMateriales_Click()
CATALOGO_DE_MATERIALES.Show
End Sub

Private Sub submnuPrendas_Click()
CATALOGO_DE_PRENDAS.Show
End Sub

Private Sub submnuPzasTrazo_Click()
CATALOGO_DE_PZAS_TRAZO.Show
End Sub

Private Sub submnuSalir_Click()
End
End Sub

Private Sub submnuTelas_Click()
CATALOGO_DE_TELAS.Show
End Sub

Private Sub smnuSastres_Click()
CATALOGO_DE_SASTRES.Show
End Sub
Private Sub submnuRegistroModelosyTelas_Click()
PEDIDO.Show
End Sub

Private Sub submnuListadePersonal_Click()
PERSONAL.Show
End Sub

Private Sub submnuTotales_Click()
TOTALES.Show
End Sub

Private Sub Timer1_Timer()
CAT = Right(CAT, 1) + Mid(CAT, 1, Len(CAT) - 1)
frmMain.Caption = CAT
End Sub

Private Sub submnuReporteOrden_de_Pedido_Click()

If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IPedXRZ", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuReporteOrden_de_PedidoG_Click()

If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IPedG", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub
Private Sub submnuN1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoN30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuN2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoN42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuN3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoN70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuRZN1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXRZM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub
Private Sub submnuRZN2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXRZM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub
Private Sub submnuRZN3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXRZM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSN1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXSM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSN2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXSM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSN3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoNXSM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuE1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoE30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuE2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoE42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuE3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoE70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuRZE1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXRZM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub
Private Sub submnuRZE2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXRZM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub
Private Sub submnuRZE3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXRZM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuSE1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXSM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuSE2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXSM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuSE3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoEXSM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuG1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoU30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuG2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoU42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuG3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoU70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuRZG1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXRZM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuRZG2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXRZM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuRZG3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXRZM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSG1_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXSM30", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSG2_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXSM42", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuSG3_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "ICoUXSM70", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If

End Sub

Private Sub submnuReporteListadepersonal_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IPersonal", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuTodoslosCoordinados_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas Seleccionadas A", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado1A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A1", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend


objAccess.CloseCurrentDatabase

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado2A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A2", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado3A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A3", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado4A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A4", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado5A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A5", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado6A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A6", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado7A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A7", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado8A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A8", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado9A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A9", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado10A_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas A10", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado1B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 1", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado2B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 2", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado3B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 3", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado4B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 4", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado5B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 5", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado6B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 6", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado7B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 7", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado8B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 8", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado9B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 9", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub

Private Sub submnuCoordinado10B_Click()
If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

    Set objAccess = New Access.Application
    On Error Resume Next
    With objAccess
    .OpenCurrentDatabase ("C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb")
    .Visible = False
    .DoCmd.OpenReport "IModelos y Telas 10", acViewPreview
    .DoCmd.Maximize
    .Application.Visible = True
    End With

While objAccess.Application.Visible = True
MsgBox "esta abierto"
Wend

    ' Cerramos Access
    objAccess.Quit

    ' Liberamos la referencia
    Set objAccess = Nothing

End If
End Sub



