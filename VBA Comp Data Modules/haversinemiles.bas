Attribute VB_Name = "haversinemiles"
Option Explicit
Function HaversineMilesTest(ByVal lat1 As Double, ByVal lon1 As Double, ByVal lat2 As Double, ByVal lon2 As Double) As Double

    Const r As Double = 3958.8 ' Earth radius miles
    Dim phi1 As Double, phi2 As Double
    Dim dPhi As Double, dLam As Double
    Dim a As Double, c As Double

    phi1 = Deg2Rad(lat1)
    phi2 = Deg2Rad(lat2)
    dPhi = Deg2Rad(lat2 - lat1)
    dLam = Deg2Rad(lon2 - lon1)
    a = Sin(dPhi / 2#) ^ 2# + Cos(phi1) * Cos(phi2) * Sin(dLam / 2#) ^ 2#

    ' Clamp a to [0,1] to avoid floating point domain issues
    If a < 0# Then a = 0#
    If a > 1# Then a = 1#

    c = 2# * WorksheetFunction.Atan2(Sqr(1# - a), Sqr(a))
    HaversineMilesTest = r * c

End Function
Private Function Deg2Rad(ByVal deg As Double) As Double
    Deg2Rad = deg * 3.14159265358979 / 180#
End Function
