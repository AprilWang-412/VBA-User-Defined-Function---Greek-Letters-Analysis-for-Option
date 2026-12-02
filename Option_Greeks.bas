Attribute VB_Name = "Q1"
Option Explicit
'Write VBA function procedures BSDelta, BSGamma, BSVega, BSRho here:





''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Black-Scholes-Merton valuation for European options on dividend-paying stocks
'
'   Inputs:
'       optType :   "c" for a call option, "p" for a put option
'       S0      :   spot price of the underlying asset
'       K       :   strike price of the option
'       T       :   time to maturity
'       r       :   continuously-compounded risk-free interest rate
'       q       :   continuously-compounded dividend yield
'       v       :   volatility of the underlying asset
'
'   Notes:
'       - Returns #NUM! if numeric inputs are invalid (e.g., T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0).
'       - Returns #VALUE! if optType is not "c" or "p".
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Function BS(ByVal optType As String, ByVal S0 As Double, ByVal K As Double, _
    ByVal T As Double, ByVal r As Double, ByVal q As Double, ByVal v As Double)

    Dim d1 As Double, d2 As Double
    
    ' Basic input validation to avoid division by zero / log of non-positive
    If T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0 Then
        BS = CVErr(xlErrNum)
        Exit Function
    End If

    d1 = (Log(S0 / K) + (r - q + v ^ 2 / 2) * T) / (v * Sqr(T))
    d2 = d1 - v * Sqr(T)
    Select Case optType
'    Select Case LCase(Trim(optType)) 'Make option type case-insensitive, and remove spaces
        Case "c"
            BS = S0 * Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, True) - K * Exp(-r * T) * WorksheetFunction.Norm_S_Dist(d2, True)
        Case "p"
            BS = K * Exp(-r * T) * WorksheetFunction.Norm_S_Dist(-d2, True) - S0 * Exp(-q * T) * WorksheetFunction.Norm_S_Dist(-d1, True)
        Case Else
            BS = CVErr(xlErrValue)
    End Select
End Function
Function BSDelta(ByVal optType As String, ByVal S0 As Double, ByVal K As Double, _
    ByVal T As Double, ByVal r As Double, ByVal q As Double, ByVal v As Double)
    
    Dim d1 As Double
    
    If T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0 Then
        BSDelta = CVErr(xlErrNum)
        Exit Function
    End If
    
    
    d1 = (Log(S0 / K) + (r - q + v ^ 2 / 2) * T) / (v * Sqr(T))
    
    Select Case optType
        Case "c"
            BSDelta = Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, True)
        Case "p"
            BSDelta = -Exp(-q * T) * WorksheetFunction.Norm_S_Dist(-d1, True)
        Case Else
            BSDelta = CVErr(xlErrValue)
    End Select
End Function
Function BSGamma(ByVal optType As String, ByVal S0 As Double, ByVal K As Double, _
    ByVal T As Double, ByVal r As Double, ByVal q As Double, ByVal v As Double)
    
    Dim d1 As Double
    
    If T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0 Then
        BSGamma = CVErr(xlErrNum)
        Exit Function
    End If
    
    
    d1 = (Log(S0 / K) + (r - q + v ^ 2 / 2) * T) / (v * Sqr(T))
    
    Select Case optType
        Case "c"
            BSGamma = (Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, False)) / (S0 * v * Sqr(T))
        Case "p"
            BSGamma = (Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, False)) / (S0 * v * Sqr(T))
        Case Else
            BSGamma = CVErr(xlErrValue)
    End Select
End Function


Function BSVega(ByVal optType As String, ByVal S0 As Double, ByVal K As Double, _
    ByVal T As Double, ByVal r As Double, ByVal q As Double, ByVal v As Double)
    
    Dim d1 As Double
    
    If T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0 Then
        BSVega = CVErr(xlErrNum)
        Exit Function
    End If
    
    
    d1 = (Log(S0 / K) + (r - q + v ^ 2 / 2) * T) / (v * Sqr(T))
    
    Select Case optType
        Case "c"
            BSVega = Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, False) * S0 * Sqr(T)
        Case "p"
            BSVega = Exp(-q * T) * WorksheetFunction.Norm_S_Dist(d1, False) * S0 * Sqr(T)
        Case Else
            BSVega = CVErr(xlErrValue)
    End Select
End Function

Function BSRho(ByVal optType As String, ByVal S0 As Double, ByVal K As Double, _
    ByVal T As Double, ByVal r As Double, ByVal q As Double, ByVal v As Double)
    
    Dim d1 As Double, d2 As Double
    
    If T <= 0 Or v <= 0 Or S0 <= 0 Or K <= 0 Then
        BSRho = CVErr(xlErrNum)
        Exit Function
    End If
    
    
    d1 = (Log(S0 / K) + (r - q + v ^ 2 / 2) * T) / (v * Sqr(T))
    d2 = d1 - v * Sqr(T)
    
    Select Case optType
        Case "c"
            BSRho = K * T * Exp(-r * T) * WorksheetFunction.Norm_S_Dist(d2, True)
        Case "p"
            BSRho = -K * T * Exp(-r * T) * WorksheetFunction.Norm_S_Dist(-d2, True)
        Case Else
            BSRho = CVErr(xlErrValue)
    End Select
End Function



