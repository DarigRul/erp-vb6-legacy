Attribute VB_Name = "numlet"
Option Explicit

Public Function NumerosALetras(xnumero, _
                               Optional tipo_moneda_plural As String = "Pesos", _
                               Optional tipo_moneda_singular As String = "Peso", _
                               Optional siglas As String = "M.N.", _
                               Optional parentesis = True) As String

    Dim cBillon, cMilMillon, cMillon, cMil, cCentavo, cRet, ccan

    If CompruebaError Then

        On Error GoTo etiqueta_error

    End If
  
    tipo_moneda_plural = IIf(IsNull(tipo_moneda_plural), "Pesos", tipo_moneda_plural)
    tipo_moneda_singular = IIf(IsNull(tipo_moneda_singular), Left(tipo_moneda_plural, Len(tipo_moneda_plural) - 1), tipo_moneda_singular)
    siglas = IIf(IsNull(siglas), "M.N.", siglas)
  
    xnumero = Abs(xnumero)
    ccan = Format(Str(xnumero), "000000000000.00")
  
    cBillon = Left(ccan, 3)
    cMilMillon = Mid(ccan, 4, 3)
    cMillon = Mid(ccan, 7, 3)
    cMil = Mid(ccan, 10, 3)
    cCentavo = Right(ccan, 2)

    If Not cBillon Like "000" Then
        cRet = lb_letra(cBillon) & " Mil"
    Else
        cRet = ""
    End If

    If Not cMilMillon Like "000" Then
        cRet = cRet & " " & lb_letra(cMilMillon) & " Millones"
    End If

    If cBillon + cMilMillon = "000001" Then
        cRet = "Un Millon"
    End If
  
    If Not cMillon Like "000" Then
        cRet = cRet & " " & lb_letra(cMillon) & " Mil"
    End If
  
    If Not cMil Like "000" Then
        cRet = cRet & " " & lb_letra(cMil)
    End If
  
    If cMillon + cMil = "000000" And Int(xnumero) > 0 Then
        cRet = cRet & " de"
    End If
  
    If Int(xnumero) = 0 Then
        cRet = "Cero"
    End If
  
    If Int(xnumero) = 1 Then
        cRet = cRet & " " & tipo_moneda_singular
    Else
        cRet = cRet & " " & tipo_moneda_plural
    End If
  
    cRet = cRet & " " & cCentavo & "/100 " & siglas
  
    NumerosALetras = IIf(parentesis, "(" & Trim(Replace(cRet, "  ", " ")) & ")", Trim(Replace(cRet, "  ", " ")))

    Exit Function

etiqueta_error:
    Err.Clear
    NumerosALetras = ""
End Function

Private Function lb_letra(xccan, Optional lprim = False)

    Dim matriz_xcCen, matriz_xcDec, matriz_xcuni

    Dim xcLet, xnUni, xnDec, xnCen, xcuni, xcDec, xcCen
  
    If CompruebaError Then

        On Error GoTo etiqueta_error

    End If
  
    lprim = IIf(IsNull(lprim), False, lprim)

    xnUni = Val(Right(xccan, 1))
    xnDec = Val(Mid(xccan, 2, 1))
    xnCen = Val(Left(xccan, 1))

    If Val(Right(xccan, 2)) < 16 Then
        xnUni = Val(Right(xccan, 2))
        xnDec = 0
    End If
  
    matriz_xcCen = Array("", "Ciento", "Doscientos", "Trescientos", "Cuatrocientos", "Quinientos", "Seiscientos", "Setecientos", "Ochocientos", "Novecientos")
    xcCen = matriz_xcCen(xnCen)
  
    matriz_xcDec = Array("", "Dieci", "Veinti", "Treinta", "Cuarenta", "Cincuenta", "Sesenta", "Setenta", "Ochenta", "Noventa")
    xcDec = matriz_xcDec(xnDec)
         
    matriz_xcuni = Array("", "Un", "Dos", "Tres", "Cuatro", "Cinco", "Seis", "Siete", "Ocho", "Nueve", "Diez", "Once", "Doce", "Trece", "Catorce", "Quince")
    xcuni = matriz_xcuni(xnUni)

    xcLet = xcCen

    If xccan = "100" Then
        xcLet = "Cien"
    ElseIf xnDec > 2 And xnUni = 0 Then
        xcLet = xcLet & " " & xcDec
    ElseIf xnDec > 2 Then
        xcLet = xcLet & " " & xcDec & " y " & xcuni
    ElseIf xnDec = 2 And xnUni = 0 Then
        xcLet = xcLet & " " & "Veinte"
    ElseIf Val(Right(xccan, 2)) > 15 Then
        xcLet = xcLet & " " & xcDec & LCase(xcuni)
    Else
        xcLet = xcLet & " " & xcuni
    End If

    lb_letra = Trim(xcLet)
  
    Exit Function

etiqueta_error:
    Err.Clear
    lb_letra = ""
End Function

