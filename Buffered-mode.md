# Buffered mode

Buffered mode allows control of multiple LEDs by setting the data and then sending colors all in one command. This feature was added to avoid limitation of VBScript inability to manipulate arrays.

Create file named BlinkStick.vbs

```vb
' The finder class looks for BlinkStick devices and returns reference to them
Set finder = CreateObject( "BlinkStickInterop.BlinkStickFinder" )

Set led = finder.FindFirst()

If led Is Nothing Then
  MsgBox "BlinkStick not found!"
Else
  call led.SetBuffered(2) ' Initialize buffer for 2 LEDs
  call led.SetIndexedColor(0, 0, 0, 25, 0) ' Set color for first LED
  call led.SetIndexedColor(0, 1, 25, 0, 0) ' Set color for second LED
  call led.Send(0) ' Send data to BlinkStick
End If
```

Run this command with 

```
cscript.exe BlinkStick.vbs
```

On 64-bit operating system, run it with 

```
C:\Windows\SysWOW64\cscript.exe BlinkStick.vbs
```