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
' WIN32 API Sleep function - used to create pauses between calls
Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
 
Private Sub SetBlinkStickData(ByRef byteArray As Variant, LEDIndex As Long, vbaColor As Long)
 
    ' byteArray : A Byte array appropriately sized for the chosen BlinkStick;
    '             eg 'Dim data(24) As Byte' for BlinkStick Square.
    '             NOTE: As the array is provided ByRef, the original array is altered.
    ' LEDIndex  : which LED are you wanting to set (zero based)
    ' vbaColor  : a Long specifying the color using VBA’s internal color representation format.
    '             Use Access's color builder dialog, the VBA.RGB() function or the
    '             VBA.ColorConstants: vbWhite, vbRed, vbGreen, vbBlue, vbYellow, vbMagenta, vbCyan
    '             Note: Using vbBlack will turn off the LED
 
    Dim R As Byte, G As Byte, B As Byte
    Dim lngStart As Long
   
    ' Three bytes per LED starting at 0
    lngStart = LEDIndex * 3
   
    ' Is the supplied array of a suitable size?
    '
    If (UBound(byteArray) < lngStart + 2) Then
   
        Err.Raise vbObjectError, "Project.SetBlinkStickData()", "The array is too small to contain the specified LEDIndex."
       
    Else
   
        ' Strip out the three primary colors
        R = vbaColor Mod 256
        G = vbaColor \ 256 Mod 256
        B = vbaColor \ 65536 Mod 256
   
        ' Order the Bytes as GRB not RGB (BlickStickInterop requires
        ' the data in GRB order [g0,r0,b0,g1,r1,b1...])
        byteArray(lngStart) = G
        byteArray(lngStart + 1) = R
        byteArray(lngStart + 2) = B
   
    End If
   
End Sub
 
Public Sub LEDConfirm()
 
    ' Lights 2 LEDs on a BlinkStick Square to act as a 'confirmation' notification
   
    ' IMPORTANT: Early binding requires a Reference to be set within
    ' the VBA Editor (Tools | References... | BlinkStickInterop)
    Dim bsFinder As BlinkStickFinder
    Dim bsSquare As BlinkStick
   
    ' To hold the Byte array required by BlinkStickInterop
    Dim data() As Byte
   
    ' BlinkStickInterop objects
    Set bsFinder = New BlinkStickFinder
    Set bsSquare = bsFinder.FindFirst()
   
    If (bsSquare Is Nothing) Then
        Err.Raise vbObjectError, "Project.LEDConfirm()", "The specified BlinkStick was not found. Is it connected?"
    Else
   
        With bsSquare
       
            ' Create a suitably sized array of Bytes to send to the BlinkStick
            ' eg for BlinkStick Square (one Byte each for Green, Red and Blue values * 8 LEDs = 24).
            ' VBA automatically initializes each element in the array to 0 (ie the LEDs are off).
            ReDim data(24)
           
            ' Available VBA color constants: vbWhite, vbRed, vbGreen, vbBlue, vbYellow, vbMagenta, vbCyan
            ' Define the colors for one or more LED
            ' Add more SetBlinkStickData calls for each extra LED you want to light
            SetBlinkStickData data, 0, vbBlue
            SetBlinkStickData data, 1, vbBlue
           
            ' Now light the BlinkStick Square
            .SetColors 0, data
   
            ' How long do you want the LED(s) to remain lit? (1000 = 1 second)
            Sleep 250
           
            ' Turn off all of the LEDs
            ' ReDimming (without Preserve) creates an array full of zeros
            ReDim data(24)
            .SetColors 0, data
       
        End With
                   
    End If
   
CleanUp:
   
    Set bsSquare = Nothing
    Set bsFinder = Nothing
 
End Sub
 
Public Sub LEDCircleAnimation(Optional vbaColor As Long = vbWhite, Optional RevolutionsCount As Long = 1, _
    Optional bsDelay As Long = 30, Optional LEDCount As Long = 8)
 
    ' Animates a BlinkStick Square such that a
    ' single LED appears to rotate around in a circle
    ' Example usage:
    ' LEDCircleAnimation vbaColor:=vbBlue
    ' LEDCircleAnimation vbaColor:=12800, RevolutionsCount:=10
 
 
    ' IMPORTANT: Early binding requires a Reference to be set within
    ' the VBA Editor (Tools | References... | BlinkStickInterop)
    Dim bsFinder As BlinkStickFinder
    Dim bsSquare As BlinkStick
   
    ' To hold the three primary colors as Bytes
    Dim R As Byte, G As Byte, B As Byte
   
    ' For the For loop
    Dim n As Long, i As Long
   
    ' BlinkStickInterop objects
    Set bsFinder = New BlinkStickFinder
    Set bsSquare = bsFinder.FindFirst()
    
    If (bsSquare Is Nothing) Then
        Err.Raise vbObjectError, "Project.LEDCircleAnimation()", "The specified BlinkStick was not found. Is it connected?"
    Else
   
        With bsSquare
       
            ' Strip out the three primary colors
            R = vbaColor Mod 256
            G = vbaColor \ 256 Mod 256
            B = vbaColor \ 65536 Mod 256
       
            ' Animation
            i = RevolutionsCount * LEDCount
            .SetDelay bsDelay
            For n = 0 To i
                .BlinkIndexed 0, (n Mod LEDCount), R, G, B
            Next n
           
        End With
       
    End If
   
CleanUp:
   
    Set bsSquare = Nothing
    Set bsFinder = Nothing
 
End Sub
```