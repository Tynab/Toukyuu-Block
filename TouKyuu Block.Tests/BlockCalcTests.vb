Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlockCalcTests
    <TestMethod>
    Public Sub ToMillimetres_ModulesBelow30()
        Assert.AreEqual(910D, ToMillimetres(1D))
        Assert.AreEqual(2275D, ToMillimetres(2.5D))
        Assert.AreEqual(30D, ToMillimetres(30D))
        Assert.AreEqual(1500D, ToMillimetres(1500D))
    End Sub

    <TestMethod>
    Public Sub Area_RoundsUpToWholeUnits()
        Dim a = New Area With {.W = 3640D, .H = 2730D}
        Assert.AreEqual(13D, a.PArea()) ' (3.64 + 2.73) * 2 = 12.74 m
        Assert.AreEqual(10D, a.SArea()) ' 9.9372 m²
    End Sub

    <TestMethod>
    Public Sub Area_ExactValuesDoNotRoundUp()
        Dim a = New Area With {.W = 1000D, .H = 2000D}
        Assert.AreEqual(6D, a.PArea())
        Assert.AreEqual(2D, a.SArea())
    End Sub

    <TestMethod>
    Public Sub BoxCount_KeepsCurrentFormula()
        ' box = Ceiling((P + S) / 30) + 1
        Assert.AreEqual(1L, BoxCount(0D, 0D))
        Assert.AreEqual(2L, BoxCount(10D, 20D))
        Assert.AreEqual(3L, BoxCount(31D, 0D))
        Assert.AreEqual(2L * BLOCKS_PER_BOX, BoxCount(10D, 20D) * BLOCKS_PER_BOX)
    End Sub
End Class
