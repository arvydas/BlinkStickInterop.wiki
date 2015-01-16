Code sample provided by [Kenton White](http://uk.linkedin.com/in/kentonwhite).

Sub-routine uses VBA’s internal colour representation format, you can use VBA’s in-built colour constants. So you can write:

```vb 
SetBlinkStickData data, 0, vbBlue
```
 
Instead of

```vb
SetBlinkStickData data, 0, &HFF0000
```

The available VBA colour constants are:

```vb 
vbBlack, vbWhite, vbRed, vbGreen, vbBlue, vbYellow, vbMagenta, vbCyan
```

vbBlack will turn off the LED.

```vb
Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
 
Public Sub LEDConfirm()
   
    Dim finder As BlinkStickFinder
    Dim led As BlinkStick
   
    Dim data() As Byte
   
    Set finder = New BlinkStickFinder
    Set led = finder.FindFirst()
   
    If (led Is Nothing) Then
        Err.Raise vbObjectError, , "BlinkStick not found."
    Else
   
        With led
 
            ' Create an array of Bytes (zeros)
            ReDim data(24)
           
            ' Define the colours for one or more LED
            SetBlinkStickData data, 0, vbBlue
            SetBlinkStickData data, 1, vbBlue
            .SetColors 0, data
   
            Sleep 250
           
            'Turn it off
            ReDim data(24)
            .SetColors 0, data
       
        End With
                   
    End If
 
End Sub
 
 
Private Sub SetBlinkStickData(ByRef data As Variant, LEDIndex As Long, vbaColor As Long)
 
    ' data     - (by Reference) a Byte array appropriately sized for the chosen BlinkStick
    ' LEDIndex - which LED are you wanting to set (zero based)
    ' vbaColor - a Long specifying the color in VBA format
    ' NOTE: The original Byte array is altered
 
    Dim R As Byte, G As Byte, B As Byte
    Dim lngStart As Long
   
    ' Assume three bytes per LED starting at 0
    lngStart = LEDIndex * 3
 
    ' Strip out the three primary colors
    R = vbaColor Mod 256
    G = vbaColor \ 256 Mod 256
    B = vbaColor \ 65536 Mod 256
   
    If (UBound(data) >= lngStart + 2) Then
        ' GRB is required by LEDs, because they expect the data as an array of [g0,r0,b0,g1,r1,b1...] 
        data(lngStart) = G
        data(lngStart + 1) = R
        data(lngStart + 2) = B
    Else
        Err.Raise vbObjectError, , "Provided array is too small to contain LEDIndex."
    End If
   
End Sub
```