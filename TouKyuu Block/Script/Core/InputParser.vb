Imports System.Globalization
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>
''' Strict parsing of what the user types, so "1,500" is 1500 and never 1.
''' </summary>
Public Module InputParser
    ''' <summary>
    ''' Largest accepted length, in millimetres (1 km).
    ''' </summary>
    Public Const MAX_LENGTH_MM As Decimal = 1000000D

    ''' <summary>
    ''' Largest accepted number of areas.
    ''' </summary>
    Public Const MAX_AREA_COUNT As Integer = 999

    ''' <summary>
    ''' Result of reading a length.
    ''' </summary>
    Public Enum LengthInput
        ''' <summary>A length above 0.</summary>
        Valid
        ''' <summary>Empty or 0: the user wants to go back one step.</summary>
        Back
        ''' <summary>Not a number we accept.</summary>
        Invalid
    End Enum

    ' 1500, 1500.5, 1,500, 1,500.5 (ASCII digits only)
    Private ReadOnly NumberPattern As New Regex("^(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?$", RegexOptions.CultureInvariant)
    Private ReadOnly CountPattern As New Regex("^[0-9]{1,3}$", RegexOptions.CultureInvariant)

    ''' <summary>
    ''' Turn full-width digits, comma, dot, letter m and spaces into ASCII, then trim.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <returns>Normalized text, never Nothing.</returns>
    Public Function NormalizeInput(text As String) As String
        If text Is Nothing Then
            Return ""
        End If
        Dim sb As New StringBuilder(text.Length)
        For Each c In text
            Select Case c
                Case "０"c To "９"c
                    sb.Append(ChrW(AscW(c) - AscW("０"c) + AscW("0"c)))
                Case "，"c
                    sb.Append(","c)
                Case "．"c
                    sb.Append("."c)
                Case "ｍ"c, "Ｍ"c
                    sb.Append("m"c)
                Case "　"c
                    sb.Append(" "c)
                Case Else
                    sb.Append(c)
            End Select
        Next
        Return sb.ToString().Trim()
    End Function

    ''' <summary>
    ''' Read a length. A value ending in "mm" is millimetres; otherwise values below 30 are modules of 910 mm.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <param name="mm">Length in millimetres when Valid, otherwise 0.</param>
    ''' <returns>Valid, Back or Invalid.</returns>
    Public Function ParseLength(text As String, ByRef mm As Decimal) As LengthInput
        mm = 0D
        Dim s = NormalizeInput(text)
        If s.Length = 0 Then
            Return LengthInput.Back
        End If
        Dim explicitMm = s.EndsWith("mm", StringComparison.OrdinalIgnoreCase)
        If explicitMm Then
            s = s.Substring(0, s.Length - 2).TrimEnd()
        End If
        If Not NumberPattern.IsMatch(s) Then
            Return LengthInput.Invalid
        End If
        Dim value As Decimal
        If Not Decimal.TryParse(s, NumberStyles.AllowThousands Or NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, value) Then
            Return LengthInput.Invalid
        End If
        If value = 0D Then
            Return LengthInput.Back
        End If
        Dim result = If(explicitMm, value, ToMillimetres(value))
        If result > MAX_LENGTH_MM Then
            Return LengthInput.Invalid
        End If
        mm = result
        Return LengthInput.Valid
    End Function

    ''' <summary>
    ''' Read the number of areas: a whole number from 1 to MAX_AREA_COUNT.
    ''' </summary>
    ''' <param name="text">Raw input.</param>
    ''' <param name="count">The count when valid, otherwise 0.</param>
    ''' <returns>True when valid.</returns>
    Public Function ParseCount(text As String, ByRef count As Integer) As Boolean
        count = 0
        Dim s = NormalizeInput(text)
        If Not CountPattern.IsMatch(s) Then
            Return False
        End If
        Dim n = Integer.Parse(s, CultureInfo.InvariantCulture)
        If n < 1 OrElse n > MAX_AREA_COUNT Then
            Return False
        End If
        count = n
        Return True
    End Function

    ''' <summary>
    ''' Format a number for display: no thousands separator, at most one decimal, 0 shows as "0".
    ''' </summary>
    ''' <param name="value">Value.</param>
    ''' <returns>Text.</returns>
    Public Function FmtNum(value As Decimal) As String
        Return value.ToString("0.#", CultureInfo.InvariantCulture)
    End Function
End Module
