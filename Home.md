Welcome to the BlinkStickInterop wiki!

## Release details

https://forums.blinkstick.com/t/blinkstick-interop-for-com-beta-release/84

## Basic usage

```vb
' The finder class looks for BlinkStick devices and returns reference to them
Dim finder As New BlinkStickFinder

' Variable to store reference to the device
Dim led As BlinkStick

' Find first BlinkStick on OS
Set led = finder.FindFirst()

If led Is Nothing Then
    MsgBox "BlinkStick not found!"
Else
    Call led.SetColor(0, 255, 0) ' Set the color of the LED to green
End If
```

## Advanced Usage

* [[BlinkStick Pro frames]]
* [[Buffered mode]]


[API reference documentation](http://arvydas.github.io/BlinkStickInterop/)