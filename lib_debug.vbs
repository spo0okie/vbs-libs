Option Explicit
Function gettype(s)

    Select Case VarType(s)
    Case 0
        gettype = "vbEnpty"
    Case 1
        gettype = "vbNull"
    Case 2
        gettype = "vbInteger"
    Case 3
        gettype = "vbLong"
    Case 4
        gettype = "vbSingle"
    Case 5
        gettype = "vbDouble"
    Case 6
        gettype = "vbCurrency"
    Case 7
        gettype = "vbDate"
    Case 8
        gettype = "vbString"
    Case 9
        gettype = "vbObject"
    Case 10
        gettype = "vbError"
    Case 11
        gettype = "vbBoolean"
    Case 12
        gettype = "vbVariant"
    Case 13
        gettype = "vbDataObject"
    Case 17
        gettype = "vbByte"
    Case 8192
        gettype = "vbArray"
    Case 8204
        gettype = "vbArray"
    Case 8209
        gettype = "vbBinary"
    End Select

End Function

Sub var_dump(expression)
    var_dump_helper expression,0
End Sub

Sub var_dump_helper(expression, tab)

    If VarType(tab) <> 2 Then tab = 0

    Dim strTab : strTab = String(tab, vbTab)

    ' Р—Р°РіРѕР»РѕРІРѕРє РѕР±СЉРµРєС‚Р°
    If IsObject(expression) Then
        On Error Resume Next
        Dim cls : cls = ""
        cls = expression.Path_.Class
        On Error GoTo 0

        If cls <> "" Then
            msg_ strTab & "WMI Object(" & cls & ")" & vbCrLf
        Else
            msg_ strTab & "Object" & vbCrLf
        End If
    ElseIf IsArray(expression) Then
        msg_ strTab & "Array(" & (UBound(expression) + 1) & ")" & vbCrLf
    End If

    msg_ strTab & "(" & vbCrLf

    Dim a, i : i = 0

    ' ---------- WMI РѕР±СЉРµРєС‚ ----------
    If IsObject(expression) Then

        On Error Resume Next
        Dim prop

        ' WMI РѕР±СЉРµРєС‚С‹ РїРѕРґРґРµСЂР¶РёРІР°СЋС‚ Properties_
        If Not IsEmpty(expression.Properties_) Then

            For Each prop In expression.Properties_
                msg_ strTab & vbTab & prop.Name & " => "

                If IsObject(prop.Value) Or IsArray(prop.Value) Then
                    var_dump_helper prop.Value, tab + 1
                Else
                    msg_ gettype(prop.Value) & "(" & prop.Value & ")" & vbCrLf
                End If
            Next

            On Error GoTo 0
            msg_ strTab & ")" & vbCrLf
            Exit Sub
        End If

        On Error GoTo 0

        ' РµСЃР»Рё РЅРµ WMI РѕР±СЉРµРєС‚ вЂ” fallback
        For Each a In expression
            msg_ strTab & vbTab & "[" & a & "] => " & TypeName(a) & vbCrLf
        Next

    ' ---------- Array ----------
    ElseIf IsArray(expression) Then
        For Each a In expression
            msg_ strTab & vbTab & "[" & i & "] => "
            If IsObject(a) Or IsArray(a) Then
                var_dump_helper a, tab + 1
            Else
                msg_ gettype(a) & "(" & a & ")" & vbCrLf
            End If
            i = i + 1
        Next

    ' ---------- Scalar ----------
    Else
        msg_ strTab & gettype(expression) & "(" & expression & ")" & vbCrLf
    End If

    msg_ strTab & ")" & vbCrLf
End Sub