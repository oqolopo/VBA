Attribute VB_Name = "XLOOKUP_UDF"
Option Explicit

' XLOOKUP-compatible user-defined function for older Excel versions.
' Supports exact and approximate matching plus forward/reverse search.
'
' Parameters
'   LookupValue   : value to search for
'   LookupArray   : one-dimensional range/array to search
'   ReturnArray   : one-dimensional range/array to return matching value from
'   [IfNotFound]  : optional fallback value when no match is found (default #N/A)
'   [MatchMode]   : 0 exact (default), -1 exact or next smaller, 1 exact or next larger,
'                   2 wildcard (* and ?)
'   [SearchMode]  : 1 first-to-last (default), -1 last-to-first
'
Public Function XLOOKUP_UDF( _
    ByVal LookupValue As Variant, _
    ByVal LookupArray As Range, _
    ByVal ReturnArray As Range, _
    Optional ByVal IfNotFound As Variant, _
    Optional ByVal MatchMode As Long = 0, _
    Optional ByVal SearchMode As Long = 1 _
) As Variant

    On Error GoTo FailWithNA

    Dim lCount As Long
    Dim rCount As Long
    lCount = LookupArray.Cells.Count
    rCount = ReturnArray.Cells.Count

    If lCount <> rCount Then
        XLOOKUP_UDF = CVErr(xlErrRef)
        Exit Function
    End If

    If SearchMode <> 1 And SearchMode <> -1 Then
        XLOOKUP_UDF = CVErr(xlErrValue)
        Exit Function
    End If

    If MatchMode < -1 Or MatchMode > 2 Then
        XLOOKUP_UDF = CVErr(xlErrValue)
        Exit Function
    End If

    Dim hasIfNotFound As Boolean
    hasIfNotFound = Not IsMissing(IfNotFound)

    Dim i As Long
    Dim startIdx As Long
    Dim endIdx As Long
    Dim stepIdx As Long

    If SearchMode = 1 Then
        startIdx = 1
        endIdx = lCount
        stepIdx = 1
    Else
        startIdx = lCount
        endIdx = 1
        stepIdx = -1
    End If

    Dim bestIdx As Long
    bestIdx = 0

    For i = startIdx To endIdx Step stepIdx
        Dim lv As Variant
        lv = LookupArray.Cells(i).Value

        If IsMatch(LookupValue, lv, MatchMode) Then
            XLOOKUP_UDF = ReturnArray.Cells(i).Value
            Exit Function
        End If

        If MatchMode = -1 Then
            If IsComparableNumeric(LookupValue, lv) Then
                If CDbl(lv) < CDbl(LookupValue) Then
                    If bestIdx = 0 Or CDbl(lv) > CDbl(LookupArray.Cells(bestIdx).Value) Then
                        bestIdx = i
                    End If
                End If
            End If
        ElseIf MatchMode = 1 Then
            If IsComparableNumeric(LookupValue, lv) Then
                If CDbl(lv) > CDbl(LookupValue) Then
                    If bestIdx = 0 Or CDbl(lv) < CDbl(LookupArray.Cells(bestIdx).Value) Then
                        bestIdx = i
                    End If
                End If
            End If
        End If
    Next i

    If bestIdx > 0 Then
        XLOOKUP_UDF = ReturnArray.Cells(bestIdx).Value
        Exit Function
    End If

    If hasIfNotFound Then
        XLOOKUP_UDF = IfNotFound
    Else
        XLOOKUP_UDF = CVErr(xlErrNA)
    End If

    Exit Function

FailWithNA:
    If Not IsMissing(IfNotFound) Then
        XLOOKUP_UDF = IfNotFound
    Else
        XLOOKUP_UDF = CVErr(xlErrNA)
    End If
End Function

Private Function IsMatch(ByVal lookupV As Variant, ByVal candidate As Variant, ByVal matchMode As Long) As Boolean
    Select Case matchMode
        Case 0
            IsMatch = ValuesEqual(lookupV, candidate)

        Case 2
            If IsError(candidate) Then
                IsMatch = False
            Else
                IsMatch = CStr(candidate) Like CStr(lookupV)
            End If

        Case Else
            IsMatch = ValuesEqual(lookupV, candidate)
    End Select
End Function

Private Function ValuesEqual(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then
        ValuesEqual = False
        Exit Function
    End If

    If IsNumeric(a) And IsNumeric(b) Then
        ValuesEqual = (CDbl(a) = CDbl(b))
    Else
        ValuesEqual = (StrComp(CStr(a), CStr(b), vbTextCompare) = 0)
    End If
End Function

Private Function IsComparableNumeric(ByVal a As Variant, ByVal b As Variant) As Boolean
    IsComparableNumeric = (Not IsError(a)) And (Not IsError(b)) And IsNumeric(a) And IsNumeric(b)
End Function
