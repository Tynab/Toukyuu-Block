Imports System.Math

''' <summary>
''' A rectangle in millimetres. Decimal keeps typed values exact, so rounding up never adds an extra unit.
''' </summary>
Public Class Area
    ''' <summary>Width in mm.</summary>
    Public Property W As Decimal

    ''' <summary>Height in mm.</summary>
    Public Property H As Decimal

    ''' <summary>
    ''' Calculate perimeter.
    ''' </summary>
    ''' <returns>Perimeter in metres, rounded up to a whole metre.</returns>
    Public Function PArea() As Decimal
        Return Ceiling((W + H) * 2D / 1000D)
    End Function

    ''' <summary>
    ''' Calculate superficies.
    ''' </summary>
    ''' <returns>Surface in m², rounded up to a whole m².</returns>
    Public Function SArea() As Decimal
        Return Ceiling(W * H / 1000000D)
    End Function
End Class
