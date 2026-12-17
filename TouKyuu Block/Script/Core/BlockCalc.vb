Imports System.Math

''' <summary>
''' Calculation rules with no UI, so they can be unit-tested.
''' </summary>
Public Module BlockCalc
    ''' <summary>
    ''' One module in millimetres. Inputs below MODULE_LIMIT are counted in modules.
    ''' </summary>
    Public Const MODULE_MM As Decimal = 910D

    ''' <summary>
    ''' Inputs below this value are modules, inputs from this value up are millimetres.
    ''' </summary>
    Public Const MODULE_LIMIT As Decimal = 30D

    ''' <summary>
    ''' Blocks in one box.
    ''' </summary>
    Public Const BLOCKS_PER_BOX As Integer = 30

    ''' <summary>
    ''' Convert an input to millimetres: values below 30 are modules of 910 mm.
    ''' </summary>
    ''' <param name="value">Input value.</param>
    ''' <returns>Millimetres.</returns>
    Public Function ToMillimetres(value As Decimal) As Decimal
        Return If(value < MODULE_LIMIT, value * MODULE_MM, value)
    End Function

    ''' <summary>
    ''' Number of boxes, unchanged from the original rule:
    ''' (perimeter in m + total surface in m²) / 30, rounded up, plus one spare box.
    ''' </summary>
    ''' <param name="perimeterM">Perimeter of the whole area, in metres (already rounded up).</param>
    ''' <param name="surfaceM2">Sum of the surfaces, in m² (each already rounded up).</param>
    ''' <returns>Boxes.</returns>
    Public Function BoxCount(perimeterM As Decimal, surfaceM2 As Decimal) As Long
        Return CLng(Ceiling((perimeterM + surfaceM2) / BLOCKS_PER_BOX)) + 1L
    End Function
End Module
