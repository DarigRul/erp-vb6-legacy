VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CALCULADORA 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Calculadora"
   ClientHeight    =   3855
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3645
   Icon            =   "Frmcalculadora.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3855
   ScaleWidth      =   3645
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "9"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   9
      Left            =   1320
      MouseIcon       =   "Frmcalculadora.frx":030A
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   1440
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   8
      Left            =   720
      MouseIcon       =   "Frmcalculadora.frx":045C
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   1440
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "7"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   7
      Left            =   120
      MouseIcon       =   "Frmcalculadora.frx":05AE
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1440
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "6"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   6
      Left            =   1320
      MouseIcon       =   "Frmcalculadora.frx":0700
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "5"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   5
      Left            =   720
      MouseIcon       =   "Frmcalculadora.frx":0852
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   4
      Left            =   120
      MouseIcon       =   "Frmcalculadora.frx":09A4
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2040
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   3
      Left            =   1320
      MouseIcon       =   "Frmcalculadora.frx":0AF6
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2640
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   2
      Left            =   720
      MouseIcon       =   "Frmcalculadora.frx":0C48
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   2640
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   1
      Left            =   120
      MouseIcon       =   "Frmcalculadora.frx":0D9A
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2640
      Width           =   495
   End
   Begin VB.CommandButton cmdNumeros 
      BackColor       =   &H00C8BDA8&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Index           =   0
      Left            =   720
      MouseIcon       =   "Frmcalculadora.frx":0EEC
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3240
      Width           =   495
   End
   Begin VB.CommandButton cmdMasMenos 
      BackColor       =   &H00C8BDA8&
      Caption         =   "+ / -"
      Height          =   495
      Left            =   1320
      MouseIcon       =   "Frmcalculadora.frx":103E
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Cambiar signo"
      Top             =   3240
      Width           =   495
   End
   Begin VB.CommandButton cmdComa 
      BackColor       =   &H00C8BDA8&
      Caption         =   "."
      Height          =   495
      Left            =   120
      MouseIcon       =   "Frmcalculadora.frx":1190
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3240
      Width           =   495
   End
   Begin VB.CommandButton cmdIgual 
      BackColor       =   &H00C8BDA8&
      Caption         =   "="
      Height          =   495
      Left            =   2160
      MouseIcon       =   "Frmcalculadora.frx":12E2
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Resultado"
      Top             =   3240
      Width           =   615
   End
   Begin VB.CommandButton cmdBorrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "CE"
      Height          =   375
      Left            =   120
      MouseIcon       =   "Frmcalculadora.frx":1440
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Borrar todo"
      Top             =   960
      Width           =   1215
   End
   Begin VB.TextBox txtPantalla 
      BackColor       =   &H00C8BDA8&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   735
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "Frmcalculadora.frx":159E
      Top             =   120
      Width           =   3375
   End
   Begin VB.TextBox txtMemoria 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C8BDA8&
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   375
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   960
      Width           =   1575
   End
   Begin VB.CommandButton cmdSeno 
      BackColor       =   &H00C8BDA8&
      Caption         =   "SENO"
      Height          =   495
      Left            =   2880
      MouseIcon       =   "Frmcalculadora.frx":15A0
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Seno"
      Top             =   3240
      Width           =   615
   End
   Begin VB.CommandButton cmdMemoria 
      BackColor       =   &H00C8BDA8&
      Caption         =   "MR"
      Height          =   495
      Left            =   2880
      MouseIcon       =   "Frmcalculadora.frx":16FE
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Introduce el resultado anterior"
      Top             =   2640
      Width           =   615
   End
   Begin VB.CommandButton cmdRaiz 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Ö"
      BeginProperty Font 
         Name            =   "Symbol"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2160
      MouseIcon       =   "Frmcalculadora.frx":185C
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Raiz Cuadrada"
      Top             =   2640
      Width           =   615
   End
   Begin VB.CommandButton cmdDividir 
      BackColor       =   &H00C8BDA8&
      Caption         =   "/"
      Height          =   495
      Left            =   2880
      MouseIcon       =   "Frmcalculadora.frx":19BA
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "División"
      Top             =   2040
      Width           =   615
   End
   Begin VB.CommandButton cmdMultiplicar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "*"
      Height          =   495
      Left            =   2160
      MouseIcon       =   "Frmcalculadora.frx":1B18
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Multiplicación"
      Top             =   2040
      Width           =   615
   End
   Begin VB.CommandButton cmdResta 
      BackColor       =   &H00C8BDA8&
      Caption         =   "-"
      Height          =   495
      Left            =   2880
      MouseIcon       =   "Frmcalculadora.frx":1C76
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Resta"
      Top             =   1440
      Width           =   615
   End
   Begin VB.CommandButton cmdSuma 
      BackColor       =   &H00C8BDA8&
      Caption         =   "+"
      Height          =   495
      Left            =   2160
      MouseIcon       =   "Frmcalculadora.frx":1DD4
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Suma"
      Top             =   1440
      Width           =   615
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Frmcalculadora.frx":1F32
      Top             =   0
   End
   Begin VB.Label lblMemoria 
      BackStyle       =   0  'Transparent
      Caption         =   "Mem:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1440
      TabIndex        =   2
      Top             =   1080
      Width           =   375
   End
End
Attribute VB_Name = "CALCULADORA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************'
'********** PROGRAMA CALCULADORA *******************'
'***************************************************'
'Descripción: Una calculadora científica simple, que
'             sigue la jerarquía matemática.
'***************************************************'
'***************************************************'

Option Explicit 'definir las variables obligatoriamente, para evitar errores.

Public bOperacion           As Boolean 'flag de operación realizada con anterioridad a este proceso

Public nNumero              As Integer 'Contador de posición en el array

Public szResultadoAnterior  As String 'para poder usar el último resultado

Public bFinalDeOperacion    As Boolean 'flag de fin de operación

Const nFinalArray           As Integer = 100 'constante del número de entradas del array. Esto se hace

'para posteriormente poder aumentar o reducir el tamaño
'del array desde aquí, sin tener que modificar cada bucle FOR
Dim arrayNO(nFinalArray, 1) As String 'array de Números-Operaciones.

Public bNegativizado        As Boolean 'si el número es negativo o no

Public bRaizOSenoEnCurso    As Boolean 'para saber si hay un seno o una raiz sin finalizar

Private Sub Form_Load()
    Aplicar_skin Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CALCULADORA = Nothing
End Sub

'|---------------CÓDIGO DE BOTONES DEL FRAME NUMEROS----------|
'|Cometido: En esta sección se engloba el código de cada botón|
'|          del frame de números.                             |
'|------------------------------------------------------------|
'**Inicio de código<

Private Sub cmdNumeros_Click(nIndex As Integer)
    txtPantalla.Text = ponerNumero(cmdNumeros(nIndex).Caption)
End Sub

Private Sub cmdNumeros_KeyPress(nIndex As Integer, nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdComa_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdMasMenos_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdComa_Click() 'pone la coma
    txtPantalla.Text = ponerNumero(".")
End Sub

Private Sub cmdMasMenos_Click() 'cambia el signo (+ por - y viceversa)
    txtPantalla.Text = cambiarSigno()
End Sub

'>Fin de código**

'########################################################################################

'|-----------CÓDIGO DE BOTONES DEL FRAME OPERACIONES----------|
'|Cometido: En esta sección se engloba el código de cada botón|
'|          del frame de operaciones                          |
'|------------------------------------------------------------|
'**Inicio de código<

Private Sub cmdSuma_Click() 'suma
    txtPantalla.Text = ponerOperacion("+")
End Sub

Private Sub cmdSuma_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdResta_Click() 'ídem, mutatis mutandis, para todo lo siguiente.
    txtPantalla.Text = ponerOperacion("-")
End Sub

Private Sub cmdResta_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdMultiplicar_Click()
    txtPantalla.Text = ponerOperacion("*")
End Sub

Private Sub cmdMultiplicar_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdDividir_Click()
    txtPantalla.Text = ponerOperacion("/")
End Sub

Private Sub cmdDividir_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdRaiz_Click()
    txtPantalla.Text = ponerOperacion("SQR(")
End Sub

Private Sub cmdRaiz_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdMemoria_Click() 'introduce el resultado anterior.

    If Not szResultadoAnterior = "0" Then txtPantalla.Text = ponerNumero(szResultadoAnterior)
End Sub

Private Sub cmdMemoria_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdSeno_Click()
    txtPantalla.Text = ponerOperacion("SEN(")
End Sub

Private Sub cmdSeno_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub cmdBorrar_Click() 'borra la pantalla y reinicia
    Call CALCULADORA.reiniciar

    'Dim mi_comando As Command
    'Dim mi_conexion As Connection
    'Dim mi_recordset As Recordset
    'Dim rst As Recordset
    '
    ''Abrir Conexion a la Base de datos
    '    Set mi_conexion = New ADODB.Connection
    '    mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\Activos\Activos Fijos.mdb;Persist Security Info=False"
    '    mi_conexion.Open
    '
    '    Dim registro As Integer
    '    Dim archivoactivo As String, facturaactivo As String
    '    Dim ruta As String, QUERY As String
    '
    '    Set rst = New ADODB.Recordset
    '
    '        With rst
    '            .Source = "SELECT NoActivo" & _
    '            " FROM TActivoFijo" & _
    '            " Order By NoActivo"
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .LockType = adLockReadOnly
    '            .CursorType = adOpenForwardOnly
    '            .Open Options:=adCmdText
    '        End With
    '
    '        While Not rst.EOF
    '
    '            archivoactivo = "I-" & rst!NoActivo & ".jpg"
    '            ruta = "\\Unialtima\Activos\Imagenes\Activos\" & archivoactivo
    '            QUERY = "UPDATE TActivoFijo" & _
    '                    " SET ImagenActivo='" & ruta & "' " & _
    '                    " WHERE NoActivo='" & rst!NoActivo & "'"
    '
    '            mi_conexion.Execute QUERY, registro, adCmdText
    '
    '        facturaactivo = "F-" & rst!NoActivo & ".jpg"
    '            ruta = "\\Unialtima\Activos\Imagenes\Facturas\" & facturaactivo
    '
    '
    '            QUERY = "UPDATE TActivoFijo" & _
    '                    " SET facturaescaneada='" & ruta & "' " & _
    '                    " WHERE NoActivo='" & rst!NoActivo & "'"
    '
    '            mi_conexion.Execute QUERY, registro, adCmdText
    '
    '            'mi_conexion.Execute QUERY, registro, adCmdText
    '
    '            rst.MoveNext
    '        Wend
    '
    '        rst.Close
    '        Set rst = Nothing
    '
    '        mi_conexion.Close
    '        Set mi_conexion = Nothing
End Sub

Private Sub cmdIgual_Click() 'muestra el resultado. si hay error, reinicia
    txtPantalla.Text = Resultado()

    If txtPantalla.Text = "Error" Then Call CALCULADORA.reiniciar
        
End Sub

'>Fin de código***

'########################################################################################

'|-----------------CÓDIGO EXTRA-------------------------------|
'|Cometido: En esta sección se engloba el código de otros     |
'|elementos                                                   |
'|------------------------------------------------------------|
'**Inicio de código<
Private Sub txtPantalla_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

Private Sub txtMemoria_KeyPress(nKey As Integer)
    Call tecla(nKey)
End Sub

'>Fin de código**

'########################################################################################

'|------------------CÓDIGO DE FUNCIONES----------------------|
'|Cometido: En esta sección se engloba el código pertene-    |
'|          ciente a las funciones necesarias para el        |
'|          correcto funcionamiento del programa.            |
'|-----------------------------------------------------------|
'**Inicio de código<

'----------------------ponerNumero(String)----------------------------------
'*Función: ponerNumero(szNumero as String, Optional reiniciar As Boolean = False) as String
'*Cometido: Muestra el número deseado en pantalla de la manera deseada.
'*Funcionamiento:Si no hay ningún número en pantalla, o un 0, pone el número dado en la
'pantalla, y también lo añade al array de número-operación en el primer lugar (lugar número
'cero).Si es una coma, añade "0,".Si hay algo en pantalla, puede pasar 2 cosas: si es el
'primer número que se introduce después de una operación, va a la siguiente posición en
'el array de números-operaciones, guarda el número, y lo muestra en pantalla a continuación
'de lo que haya. Si no es el primer número introducido después de una operación, sino que es
'la continuación del número que se desea meter, se actualiza el número en la posición actual
'del array de números-operaciones, y se añade el número deseado al final de lo que haya en
'pantalla.
'---------------------------------------------------------------------------------------
Public Function ponerNumero(szNumero As String, _
                            Optional reiniciar As Boolean = False) As String

    Static bComa          As Boolean

    Static szNumeroActual As String

    Dim dummyVariable     As String
    
    If reiniciar = True Then 'reinicia la función
        bComa = False
        ponerNumero = "0"
        szNumeroActual = ""
        dummyVariable = ""

        Exit Function

    End If
    
    If bFinalDeOperacion = True Then 'si ya se ha acabado, reiniciar
        Call CALCULADORA.reiniciar
    End If
    
    If bOperacion = True Then
        bComa = False 'si a habido una operación, se puede volver a poner coma, ya que
        'le seguirá un número nuevo
        bNegativizado = False 'pos lo mismo, el número no está negativizado. Es un número
        'nuevo
    End If
    
    If bNegativizado = True Then  'si hay un número negativo
        ponerNumero = txtPantalla.Text 'no hacer nada, ya que ahora hay que meter una opera-

        'ción. Si se quiere manipular el número, se debe de
        'transformar a positivo (mea culpa...)
        Exit Function

    End If
    
    If txtPantalla.Text = "" Or txtPantalla.Text = "0" Then 'si hay un 0 en pantalla
        If szNumero = "." And bComa = False Then 'si es una coma
            bComa = True 'hacer que no se puden poner más comas
            ponerNumero = "0." 'poner en pantalla "0,"
            szNumeroActual = ponerNumero 'el numero actual es "0,"
            arrayNO(nNumero, 0) = szNumeroActual 'introducir el número en el array

            Exit Function

        End If

        szNumeroActual = szNumero 'si no es una coma, el número actual es el número que
        'se quiere introducir
        arrayNO(nNumero, 0) = szNumeroActual 'introducirlo también en el array
        ponerNumero = szNumero 'poner en la pantalla el número

        Exit Function

    Else

        If bOperacion = True Then 'si en la pantalla no hay un 0 y ha habido una

            'operación en último lugar
            If szNumero = "." And bComa = False Then 'si es una coma
                bComa = True 'evitar que se introduzcan mas comas
                nNumero = nNumero + 1 'pasar a la siguiente posición del array, ya que
                'tras una operación debe venir un número nuevo
                szNumeroActual = "" 'el número actual se resetea
                bOperacion = False 'ya no hay operación anterior, puesto que ahora se
                'está introduciendo un número
                ponerNumero = txtPantalla.Text & "0" & szNumero 'añadir al final de lo
                'que halla en pantalla "0,"
                szNumeroActual = "0" & szNumero 'el número actual es "0,"
                arrayNO(nNumero, 0) = szNumeroActual 'introducirlo en el array

                Exit Function

            End If

            'si no es una coma
            nNumero = nNumero + 1 'pasar a la siguiente posición del array, ya que tras
            'una operación debe venir un número nuevo
            szNumeroActual = "" 'se resetea el número actual
            bOperacion = False 'ya no hay operación anterior, puesto que ahora se está
            'introduciendo un número
            ponerNumero = txtPantalla.Text & szNumero 'añadir el número al final de lo
            'halla en pantalla
            szNumeroActual = szNumero 'el número actual es este número
            arrayNO(nNumero, 0) = szNumeroActual 'añadir el número al array
        Else 'si no hay una operación antes de introducir el número

            If szNumero = "," Then 'si es una coma lo que se quiere introducir
                If bComa = True Then 'si ya había coma
                    ponerNumero = txtPantalla.Text 'no hacer nada

                    Exit Function

                End If

                'si no hay comas en éste número
                bComa = True 'ya no se pueden poner mas comas en éste número
                ponerNumero = txtPantalla.Text & szNumero 'añadir la coma al final de
                'lo que halla en pantalla
                szNumeroActual = szNumeroActual & szNumero 'y también al final del núme-
                'ro actual
                arrayNO(nNumero, 0) = szNumeroActual 'y actualizar el array de números

                Exit Function

            End If

            'si no es una coma
            ponerNumero = txtPantalla.Text & szNumero
            szNumeroActual = szNumeroActual & szNumero
            arrayNO(nNumero, 0) = szNumeroActual 'y actualizar el array de números

            Exit Function

        End If
    End If
        
End Function

'---------------------------ponerOperacion(string)---------------------------------------
'*Función: ponerOperacion(operacion As String) as String
'*Cometido:Pone la operación en pantalla de la forma deseada
'*Funcionamiento: Si hay un 0 en pantalla, no hace nada, excepto si se quiere introducir
'la raíz o el seno de un número, que sí que lo pone. Si no hay un cero en pantalla, y
'tampoco se ha introducido ya una operación (exceptuando la raiz y el seno), se introduce
'la operación deseada. Para introducir una raiz o un seno, debe de haberse introducido justo
'antes una de las otras operaciones binarias, y no existir ya un seno o una raiz, sin otra
'operación de por medio. Si es así, lo introduce. Si ya hay un seno o raiz metidos, pero sin
'finalizar (sin el paréntesis de cierre, que simboliza el fin de esa operación), se finaliza.
'---------------------------------------------------------------------------------------

Function ponerOperacion(szOperacion As String, _
                        Optional reiniciar As Boolean = False) As String

    Static bYaHayParentesis     As Boolean 'indica si se ha introducido una raiz o un seno sin

    'finalizar aún
    Static bFinalizarParentesis As Boolean 'indica si es necesario cerrar el seno o la raiz

    If reiniciar = True Then 'reinicia la función
        bYaHayParentesis = False
        bFinalizarParentesis = False

        Exit Function

    End If
    
    If bFinalDeOperacion = True Then Call CALCULADORA.reiniciar 'se se ha aca-
    'bado, y en caso de que se ponga una raiz o un seno (las
    'únicas operaciones permitidas para poner al principio)
    'reiniciar
    
    If bFinalizarParentesis = True And Not arrayNO(nNumero, 0) = "" Then 'si hay un seno o
        'una raiz sin finalizar...
        bFinalizarParentesis = False 'ya esta finalizada
        txtPantalla.Text = txtPantalla.Text & ")" 'poner el paréntesis de cierre
        bRaizOSenoEnCurso = False
    End If
    
    If bRaizOSenoEnCurso = True Then 'si hay una raiz o un seno en curso, no hacer nada.
        ponerOperacion = txtPantalla.Text

        Exit Function

    End If
    
    If txtPantalla.Text = "" Or txtPantalla.Text = "0" Or bFinalDeOperacion = True Then 'si

        'hay un 0 en pantalla, o se ha dado al igual...
        If szOperacion = "SQR(" Then 'si se quiere introducir una raiz
            Call CALCULADORA.reiniciar 'reiniciar el programa
            bFinalizarParentesis = True 'se necesita finalizar la raiz
            bYaHayParentesis = True 'ya hay raiz
            arrayNO(nNumero, 1) = "SQR" 'introducir la operación en la parte de operaciones
            'del array de números-operaciones
                                    
            nNumero = nNumero + 1 'pasar a la siguiente posición en el array de
            'números-operaciones. Esto se hace porque la raiz actúa
            'sobre el número de la siguiente posición a ella en el
            'array, y este número aún está por introducir. Esto funciona,
            'pero no es perfecto, ya que deja sin ocupar un hueco para
            'un número en el array, en la posición en la que está el SQR,
            'desperdiciando memoria... Voy a hacer un dibujillo para
            'que se entienda mejor:
            '|---------|-------|
            '| Números | Opers |
            '|---------|-------|
            '|"34"     |"+"    |
            '|---------|-------|
            '|""       |"SQR"  |
            '|---------|-------|
            '|"25"     |"-"    |
            '|---------|-------|
            '|"48"     |"/"    |
            '|---------|-------|
            '|......etc.
            'Bueno, no todo iba a ser perfecto xD.
                                
            ponerOperacion = "SQR(" 'poner la operación en pantalla
            bRaizOSenoEnCurso = True 'lógico, no? xD

            Exit Function

        End If

        If szOperacion = "SEN(" Then 'se hace para el seno lo mismo que para la raíz
            Call CALCULADORA.reiniciar
            bFinalizarParentesis = True
            bYaHayParentesis = True
            arrayNO(nNumero, 1) = "SEN" 'lo único diferente es que se introducie "SEN" en
            'lugar de "SQR" en el array
            nNumero = nNumero + 1
            ponerOperacion = "SEN("
            bRaizOSenoEnCurso = True

            Exit Function

        End If
            
        ponerOperacion = txtPantalla.Text 'si no es un seno ni una raiz, no hacer nada

        Exit Function

    End If
    
    If bOperacion = True And szOperacion = "SQR(" And bYaHayParentesis = False Then 'si no
        'hay un 0 en pantalla, y se ha realizado una operación justo antes,
        'y se quiere introducir una raiz, y no hay una raiz o un seno ya
        'introducido...
        bFinalizarParentesis = True 'se tiene que cerrar la raiz
        bYaHayParentesis = True 'ahora sí que hay una seno o una raiz
        nNumero = nNumero + 1 'se va a la siguiente posición en el array. El porqué de esto
        'ya lo he explicado anteriormente.
        arrayNO(nNumero, 1) = "SQR" 'se introducie la raiz en la sección de operaciones del
        'array
        ponerOperacion = txtPantalla.Text & "SQR(" 'se añade "SQR(" al final de lo que
        'halla en pantalla
        bRaizOSenoEnCurso = True

        Exit Function

    End If
    
    If bOperacion = True And szOperacion = "SEN(" And bYaHayParentesis = False Then 'se hace
        'lo mismo para el seno que para la raiz...
        bFinalizarParentesis = True
        bYaHayParentesis = True
        nNumero = nNumero + 1
        arrayNO(nNumero, 1) = "SEN" '...excepto esto, claro xD
        ponerOperacion = txtPantalla.Text & szOperacion
        bRaizOSenoEnCurso = True

        Exit Function

    End If
        
    If bOperacion = False And Not szOperacion = "SEN(" And Not szOperacion = "SQR(" Then 'si
        'no se ha introducido una operación justo antes, y no se quiere intro-
        'ducir un seno o una raiz
        bYaHayParentesis = False 'no hay seno ni raiz
        bOperacion = True 'se ha introducido una operación
        arrayNO(nNumero, 1) = szOperacion 'introducir la operación en la sección de opera-
        'ciones del array de números-operaciones
        ponerOperacion = txtPantalla.Text & szOperacion 'poner la operación en pantalla
        'a continuación de lo que halla en la misma
    Else 'si ya hay una operación, y no se quiere introducir ni un seno ni un coseno
        ponerOperacion = txtPantalla.Text 'no hacer nada
    End If

End Function

'---------------------------reiniciar()-----------------------------------------
'*Sub: reiniciar() as String
'*Cometido: Reinicia todo el programa.
'*Funcionamiento: Activa las secciones de reinicialización de todas las funciones, y resetea
'a su valor original las variables globales
'---------------------------------------------------------------------------------------

Sub reiniciar()

    Dim dummyVariable As String 'variable que solo vale para poder llamar a las funciones

    Dim nOperacion    As Integer 'para poder borrar la sección de operaciones del array con

    'un bucle for...next

    dummyVariable = ponerNumero("", True) 'resetear ponerNumero()
    dummyVariable = Resultado(True) 'resetear resultado()
    dummyVariable = ponerOperacion("", True) 'resetear ponerOperacion()
    dummyVariable = cambiarSigno(True) 'resetear cambiarSigno()
    bOperacion = False

    For nNumero = 0 To nFinalArray Step 1 'bucle de limpieza del array
        For nOperacion = 0 To 1 Step 1 'limpia la sección número y la de operaciones
            arrayNO(nNumero, nOperacion) = "" 'poner la sección que sea a ""
        Next nOperacion
    Next nNumero

    bFinalDeOperacion = False 'resetear variables globales
    nNumero = 0
    nOperacion = 0 'y las de este sub también, por supuesto xD
    bRaizOSenoEnCurso = False
    dummyVariable = ""
    txtPantalla.Text = "0"
End Sub

'----------------------resultado()----------------------------------
'*Función: resultado(Optional reiniciar As Boolean = False) as String
'*Cometido: Mostrar el resultado de la operación matemática introducida, respetando la
'jerarquía matemática.
'*Funcionamiento: Primero rastrea la sección de operaciones del array de números-operaciones
'en busca de raizes y senos. Una vez finalizado, hace lo mismo en busca de multiplicaciones
'y divisiones. Y por último, lo propio con sumas y restas. Esto soluciona de manera sencilla
'el problema de la jerarquía matemática, ya que efectúa en primer lugar las operaciones de
'mayor prioridad en la jerarquía, y manteniendo el orden de introducción de las mismas si
'hay varias.
'----------------------------------------------------------------------------
Function Resultado(Optional reiniciar As Boolean = False) As String

    Dim szResultado As String 'el resultado de la operación

    If reiniciar = True Then 'reinicia la función
        szResultado = "0"

        Exit Function

    End If
    
    If bOperacion = True Or bRaizOSenoEnCurso = True Then  'si hay una operación sin
        'finalizar o una raiz o un seno en curso,
        Resultado = txtPantalla.Text 'no hacer nada

        Exit Function

    End If

    If txtPantalla.Text = "" Or txtPantalla.Text = "0" Then 'si hay un 0 en pantalla
        Resultado = txtPantalla.Text 'no hacer nada

        Exit Function

    End If

    szResultado = arrayNO(0, 0) 'el resultado ahora es la primera entrada de la sección de
    'números del array
    nNumero = 0 'nos situamos en la primera posición del array

    For nNumero = 0 To nFinalArray Step 1 'bucle que rastrea en busca de raizes y senos
        
        If arrayNO(nNumero, 1) = "SQR" Then 'si encuentra una raiz
            arrayNO(nNumero + 1, 0) = raiz(arrayNO(nNumero + 1, 0)) 'hacer la raiz del

            'número que se encuentre en la sección de números del array, pero
            'en la posición siguiente a donde se encontró la raiz, y guardarla
            'en esa misma posición, es decir, la siguiente a donde se encuentre
            'la raiz
            If arrayNO(nNumero + 1, 0) = "Error" Then 'si da error, devolver "Error"
                Resultado = "Error"
                
                Exit Function

            End If

            subir 'reordenar el array
        Else

            If arrayNO(nNumero, 1) = "SEN" Then 'si se encuentra un seno
                arrayNO(nNumero + 1, 0) = seno(arrayNO(nNumero + 1, 0)) 'igual que raiz
                subir
            End If
        End If
        
    Next nNumero
    
    For nNumero = 0 To nFinalArray Step 1 'bucle que rastrea las multiplicaciones
        'y divisiones

        If arrayNO(nNumero, 1) = "*" Then 'si se encuentra una multiplicacion
        
            'lo siguiente hace esto: guarda en la siguiente posición de la sección números
            'del array, el producto del número que hay en la posición actual por el de la
            'posición siguiente. Se guarda en la siguiente posición, porque al reordenar la
            'matriz, se sobreescribe la posición actual con la información de la inmediata-
            'mente posterior.
            'Así conseguimos que se quede el resultado de la operación, seguido de la
            'operación que tuviera el segundo número, si es que la hay. Venga, me curro
            'otro dibu para que se entienda mejor xD:
            'Esto es lo que podría haber ahora:
            '|------|------|
            '|NUMS  |OPS   |
            '|------|------|
            '|"43"  |"+"   |
            '|"5"   |"*"   |
            '|"2"   |"-"   |
            '|"27"  |....etc.
            'Así queda despues de efectuar el producto, pero antes de reordenar la matriz:
            '|------|------|
            '|NUMS  |OPS   |
            '|------|------|
            '|"43"  |"+"   |
            '|"5"   |"*"   |
            '|"10"  |"-"   |
            '|"27"  |....etc.
            'Y así después de reordenarla:
            '|------|------|
            '|NUMS  |OPS   |
            '|------|------|
            '|"43"  |"+"   |
            '|"10"  |"-"   |
            '|"27"  |....etc.
            '
            '¿Ahora está mas claro?, espero que si...
            'pos es esto lo que lo hace:
            arrayNO(nNumero + 1, 0) = multiplica(arrayNO(nNumero, 0), arrayNO(nNumero + 1, 0))
            subir 'y aquí se reordena el array
            nNumero = nNumero - 1 'se vuelve atrás una posición en
            'el rastreo, ya que al reordenar el array, y continuar
            'nos saltaríamos la que antes era la siguiente posición,
            'haciendo esto se chequea de nuevo esta posición (que
            'ahora es la que antes era la siguiente, recuerdo)
            'por si hay una multiplicación o división.
        Else

            If arrayNO(nNumero, 1) = "/" Then 'si se encuentra una división...
                'se hace lo mismo que para la multiplicación
                arrayNO(nNumero + 1, 0) = divide(arrayNO(nNumero, 0), arrayNO(nNumero + 1, 0))

                If arrayNO(nNumero + 1, 0) = "Error" Then 'si da error, devolver "Error"
                    Resultado = "Error"

                    Exit Function

                End If

                subir 'reordenar el array
                nNumero = nNumero - 1 'lo mismo que en multiplicar
            End If
        End If
        
    Next nNumero

    For nNumero = 0 To nFinalArray Step 1 'bucle de rastreo de sumas y restas. se hace
        'lo mismo que para el de multiplicaciones y divi-
        'siones, mutatis mutandis.
            
        If arrayNO(nNumero, 1) = "+" Then
            arrayNO(nNumero + 1, 0) = suma(arrayNO(nNumero, 0), arrayNO(nNumero + 1, 0))
            subir
            nNumero = nNumero - 1
        Else

            If arrayNO(nNumero, 1) = "-" Then
                arrayNO(nNumero + 1, 0) = resta(arrayNO(nNumero, 0), arrayNO(nNumero + 1, 0))
                subir
                nNumero = nNumero - 1
            End If
        End If
        
    Next nNumero

    Resultado = arrayNO(0, 0) 'ahora en el array, lo único que hay es el resultado final
    'en la posición 0 de la sección de números, y lo demás,
    'vacío. Se devuelve esta posición.
    szResultado = arrayNO(0, 0) 'el resultado, es la posición 0,0 del array
    szResultadoAnterior = szResultado 'se guarda el resultado para posterior uso
    txtMemoria.Text = szResultadoAnterior
    bFinalDeOperacion = True 'se ha finalizado la operación

End Function

'----------------------suma(string,string)----------------------------------
'*Función: suma(szNumero1 As String, szNumero2 As String) As String
'*Cometido: Suma dos números dados y devuelve el resultado
'*Funcionamiento: simplemente suma el valor de los strings proporcionados
'----------------------------------------------------------------------------

Function suma(szNumero1 As String, szNumero2 As String) As String

    suma = CDbl(szNumero1) + CDbl(szNumero2)

End Function

'----------------------resta(string,string)----------------------------------
'*Función: resta(szNumero1 As String, szNumero2 As String) As String
'*Cometido: Resta dos números dados y devuelve el resultado
'*Funcionamiento: simplemente suma el valor del segundo string al primer string
'----------------------------------------------------------------------------

Function resta(szNumero1 As String, szNumero2 As String) As String

    resta = CDbl(szNumero1) - CDbl(szNumero2)

End Function

'----------------------multiplica(string,string)----------------------------------
'*Función: multiplica(szNumero1 As String, szNumero2 As String) As String
'*Cometido: halla el producto de dos números dados, y devuelve el resultado
'*Funcionamiento: simplemente multiplica el valor del primer string por el segundo
'----------------------------------------------------------------------------

Function multiplica(szNumero1 As String, szNumero2 As String) As String

    multiplica = CDbl(szNumero1) * CDbl(szNumero2)

End Function

'----------------------divide(string,string)----------------------------------
'*Función: divide(szNumero1 As String, szNumero2 As String) As String
'*Cometido: Divide un número dado entre otro también dado, y devuelve el resultado
'*Funcionamiento: simplemente divide el valor del primer string por el segundo
'----------------------------------------------------------------------------
Function divide(szNumero1 As String, szNumero2 As String) As String

    If Not szNumero2 = "0" Then 'si el divisor no es 0
        divide = CDbl(szNumero1) / CDbl(szNumero2) 'dividir
    Else 'si lo es, lanzar error
        MsgBox "Error: division entre cero en: " & arrayNO(nNumero, 0) & arrayNO(nNumero, 1) & arrayNO(nNumero + 1, 0), vbExclamation, "Error"
        divide = "Error"
    End If

End Function

'----------------------raiz(string)----------------------------------
'*Función: suma(szNumero1 as string) As String
'*Cometido: Halla la raiz cuadrada de un número dado, devolviendo el resultado
'*Funcionamiento: Pues eso, halla la raiz xD
'----------------------------------------------------------------------------
Function raiz(szNumero As String) As String
    
    If Not CDbl(szNumero) < 0 Then 'si no es menor que cero
        raiz = Sqr(CDbl(szNumero)) 'hallar la raiz
    Else 'si lo és, lanzar error
        MsgBox "Error: Raiz de número negativo en: " & arrayNO(nNumero, 1) & "(" & arrayNO(nNumero + 1, 0) & ")", vbExclamation, "Error"
        raiz = "Error"
    End If

End Function

'----------------------seno(string)----------------------------------
'*Función: seno(szNumero1 as string) As String
'*Cometido: Halla el seno de un número dado, pasándolo primero a radianes,
'devolviendo el resultado
'*Funcionamiento: Pasa a radianes el número dado, y halla el seno
'----------------------------------------------------------------------------
Function seno(szNumero As String) As String

    seno = Sin(CDbl(szNumero) * 3.14159265358979 / 180) 'pasar a radianes y hallar el seno
    
End Function

'----------------------subir()----------------------------------
'*Sub: subir(void)
'*Cometido: Reordena la matriz, subiendo una posición cada posición.
'*Funcionamiento: Copia la información de la posición siguiente en la posición actual
'----------------------------------------------------------------------------

Private Sub subir()

    Dim i As Integer 'necesaria para el bucle for
    
    i = nNumero 'para empezar a subir desde la posición actual en la que lo haya dejado
    'la función resultado()
    
    For i = i To nFinalArray - 1 Step 1 'bucle ordenación
        arrayNO(i, 0) = arrayNO(i + 1, 0) 'copiar la información de la sección número del
        'array de la posición siguiente en la posición
        'actual.
        arrayNO(i, 1) = arrayNO(i + 1, 1) 'lo mismo con la sección operación.
    Next i

End Sub

'----------------------cambiarSigno()----------------------------------
'*Función: cambiarSigno(Optional reiniciar As Boolean = False) As String
'*Cometido: Cambia el signo del número deseado.
'*Funcionamiento: Si el número es positivo, lo convierte en negativo formateado como
'(-número), y lo acutaliza en el array como -número. Si es negativo, lo convierte a positivo
'formateado como número, y lo actualiza en el array como número.
'----------------------------------------------------------------------

Function cambiarSigno(Optional reiniciar As Boolean = False) As String

    Static szNumeroCambiado As String 'para saber como era el número

    Dim nPuntoDeReemplazo   As Integer 'dónde se tiene que reemplazar la cadena
    
    If reiniciar = True Then 'resetea la función
        szNumeroCambiado = ""
        nPuntoDeReemplazo = 0
        cambiarSigno = ""

        Exit Function

    End If
    
    If bOperacion = True Then 'si hay una operación en curso, no hacer nada
        cambiarSigno = txtPantalla.Text

        Exit Function

    End If
    
    If bNegativizado = False Then szNumeroCambiado = arrayNO(nNumero, 0) 'si el número no es
    'negativo, el número que hay que buscar es el que está en el
    'array de números, ya que el formato es igual
                            
    'lo siguiente hace esto: se coge el punto de reemplazo del resultado de la
    'longitud del string de la pantalla menos la longitud del string del número que se
    'desea reemplazar. Esto nos sitúa justo delante del número a reemplazar.
    
    nPuntoDeReemplazo = Len(txtPantalla.Text) - Len(szNumeroCambiado)
    
    If arrayNO(nNumero, 0) = "0" Or arrayNO(nNumero, 0) = "" Then 'si hay un 0 en pantalla
        cambiarSigno = txtPantalla.Text 'no hacer nada

        Exit Function

    End If
    
    If arrayNO(nNumero, 0) > 0 Then 'si el número es positivo
        szNumeroCambiado = "(" & CDbl(arrayNO(nNumero, 0)) * -1 & ")" 'formatear el número
        'como (-número)
        txtPantalla.Text = Left(txtPantalla.Text, nPuntoDeReemplazo) 'guardar todo lo que
        'esté en la pantalla hasta la posición del número que queremos cambiar
        cambiarSigno = txtPantalla.Text & szNumeroCambiado 'añadir el (-número) al final
        'de lo que había en pantalla sobreescribiendo la posición
        'del número anterior
        arrayNO(nNumero, 0) = CDbl(arrayNO(nNumero, 0)) * -1 'actualizar el número en el array
        bNegativizado = True 'el número es negativo

        Exit Function

    End If
    
    If arrayNO(nNumero, 0) < 0 Then 'si es negativo se hace lo mismo que si es positivo,
        'per formateando el número como número, y actualizando el número en el array a
        'positivo
        arrayNO(nNumero, 0) = CDbl(arrayNO(nNumero, 0)) * -1
        txtPantalla.Text = Left(txtPantalla.Text, nPuntoDeReemplazo)
        szNumeroCambiado = arrayNO(nNumero, 0)
        cambiarSigno = txtPantalla.Text & szNumeroCambiado
        szNumeroCambiado = CDbl(arrayNO(nNumero, 0)) * -1
        bNegativizado = False 'ya no es negativo

        Exit Function

    End If
              
    If Left(txtPantalla.Text, 4) = "SQR(" Or Left(txtPantalla.Text, 4) = "SEN(" Then

        'si hay raiz o seno
        If Len(txtPantalla.Text) = 4 Then 'si solo hay en pantalla la raiz o el seno
            txtPantalla.Text = Left(txtPantalla.Text, 4) 'capturar la región de pantalla
            'deseada
            cambiarSigno = txtPantalla.Text & szNumeroCambiado 'poner el número formateado
            'a continuación de "SQR(" o "SEN("
            arrayNO(nNumero, 0) = CDbl(arrayNO(nNumero, 0)) * -1 'actualizar el número
            'en el array
            bNegativizado = True 'el número es negativo

            Exit Function

        Else 'si hay mas operaciones detrás
            cambiarSigno = szNumeroCambiado 'introducir el número ya formateado
            arrayNO(nNumero, 0) = CDbl(arrayNO(nNumero, 0)) * -1 'actualizar el número en
            'el array
            bNegativizado = True 'el número es negativo

            Exit Function

        End If
    End If
    
End Function

'----------------------telca(integer)----------------------------------
'*Sub: tecla(nTecla as integer)
'*Cometido: Llama a la sub dependiendo de qué tecla se pulse
'*Funcionamiento: Estudia el código de la tecla, y llama a la sub.
'----------------------------------------------------------------------

Private Sub tecla(nTecla As Integer)

    If nTecla = 13 Then Call cmdIgual_Click
    If nTecla = 48 Then Call cmdNumeros_Click(0)
    If nTecla = 49 Then Call cmdNumeros_Click(1)
    If nTecla = 50 Then Call cmdNumeros_Click(2)
    If nTecla = 51 Then Call cmdNumeros_Click(3)
    If nTecla = 52 Then Call cmdNumeros_Click(4)
    If nTecla = 53 Then Call cmdNumeros_Click(5)
    If nTecla = 54 Then Call cmdNumeros_Click(6)
    If nTecla = 55 Then Call cmdNumeros_Click(7)
    If nTecla = 56 Then Call cmdNumeros_Click(8)
    If nTecla = 57 Then Call cmdNumeros_Click(9)
    If nTecla = 27 Then Call cmdBorrar_Click
    If nTecla = 46 Then Call cmdComa_Click
    If nTecla = 47 Then Call cmdDividir_Click
    If nTecla = 42 Then Call cmdMultiplicar_Click
    If nTecla = 43 Then Call cmdSuma_Click
    
End Sub
'>Fin de código**

'**EOF**

