Attribute VB_Name = "Module1"

Public Function DumpRstToExcel(rst As ADODB.Recordset, _
                               StartRow As Long, _
                               StartCol As Long, _
                               Optional xlApp As Excel.Application, _
                               Optional xlWb As Excel.Workbook, _
                               Optional xlWs As Excel.Worksheet) As Integer

    '--------------------------------------------------------------------------нн-----
    'Copies a recordset to Excel worksheet 'xlWs' in workbook 'xlWb'
    '
    'Parameters:
    '  rst   - recordset to copy to Excel.
    '  StartRow   - Row where the Function starts writing data in worksheet
    '  StartCol   - Col where the Function starts writing data in worksheet
    '  xlApp   - Excel application object
    '  xlWb   - Excel workbook object
    '  xlWs   - Excel worksheet object
    '  StrWs      - The name worksheet containing data to import.
    '
    'Based on code available from MSDN - thanks Microsoft.
    '--------------------------------------------------------------------------нн-----

    Dim recArray As Variant

    Dim strDB    As String

    Dim fldCount As Integer

    Dim recCount As Long

    Dim icol     As Integer

    Dim irow     As Integer

    ' Copy field names to the first row of the worksheet
    fldCount = rst.Fields.count

    For icol = StartCol To fldCount + StartCol - 1
        xlWs.Cells(StartRow, icol).value = rst.Fields(icol - 1).Name
    Next

    With xlWs.Range(xlWs.Cells(StartRow, 1).Address).CurrentRegion
        .Font.Bold = True
        .Interior.ColorIndex = 15
        .Interior.Pattern = xlSolid
        .Interior.PatternColorIndex = xlAutomatic
    End With

    ' Check version of Excel
    If Val(Mid(xlApp.Version, 1, InStr(1, xlApp.Version, ".") - 1)) > 8 Then
        'EXCEL 2000 or 2002: Use CopyFromRecordset

        ' Copy the recordset to the worksheet, starting in cell A2
        xlWs.Cells(StartRow + 1, StartCol).CopyFromRecordset rst
        'Note: CopyFromRecordset will fail if the recordset
        'contains an OLE object field or array data such
        'as hierarchical recordsets

    Else
        'EXCEL 97 or earlier: Use GetRows then copy array to Excel

        ' Copy recordset to an array
        recArray = rst.GetRows
        'Note: GetRows returns a 0-based array where the first
        'dimension contains fields and the second dimension
        'contains records. We will transpose this array so that
        'the first dimension contains records, allowing the
        'data to appears properly when copied to Excel

        ' Determine number of records

        recCount = UBound(recArray, 2) + 1 '+ 1 since 0-based array

        ' Check the array for contents that are not valid when
        ' copying the array to an Excel worksheet
        For icol = 0 To fldCount - 1
            For irow = 0 To recCount - 1

                ' Take care of Date fields
                If IsDate(recArray(icol, irow)) Then
                    recArray(icol, irow) = Format(recArray(icol, irow))
                    ' Take care of OLE object fields or array fields
                ElseIf IsArray(recArray(icol, irow)) Then
                    recArray(icol, irow) = "Array Field"
                End If

            Next irow 'next record
        Next icol 'next field

        ' Transpose and Copy the array to the worksheet,
        ' starting in cell A2
        xlWs.Cells(StartRow + 1, StartCol).Resize(recCount, fldCount).value = TransposeDim(recArray)
    End If

End Function

Function TransposeDim(v As Variant) As Variant
    ' Custom Function to Transpose a 0-based array (v)

    Dim x         As Long, y As Long, Xupper As Long, Yupper As Long

    Dim tempArray As Variant

    Xupper = UBound(v, 2)
    Yupper = UBound(v, 1)

    ReDim tempArray(Xupper, Yupper)

    For x = 0 To Xupper
        For y = 0 To Yupper
            tempArray(x, y) = v(y, x)
        Next y
    Next x

    TransposeDim = tempArray

End Function

