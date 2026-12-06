

Add-Type @"
using System;
using System.Runtime.InteropServices;

public class MouseUtil
{
	[DllImport("user32.dll")]
	public static extern bool SetCursorPos(int X, int Y);

	[DllImport("user32.dll")]
	public static extern void mouse_event(
		uint dwFlags,
		uint dx,
		uint dy,
		uint dwData,
		UIntPtr dwExtraInfo
	);
}
"@


function Move-Mouse($x, $y)
{
	[MouseControl]::SetCursorPos($x, $y)
}

function Click-LeftMouse()
{
	# Left Down
	[MouseControl]::mouse_event(
		0x0002,
		0,
		0,
		0,
		[UIntPtr]::Zero
	)

	Start-Sleep -Milliseconds 50

	# Left Up
	[MouseControl]::mouse_event(
		0x0004,
		0,
		0,
		0,
		[UIntPtr]::Zero
	)
}

function Click-MousePosition($x, $y)
{
	# 移动鼠标
	Move-Mouse($x, $y)

	Start-Sleep -Milliseconds 100

	# 单击左键
	Click-LeftMouse()
}

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

function Capture-Screen(
	[int]$X,
	[int]$Y,
	[int]$Width,
	[int]$Height,
	[string]$Path
) {
	$bitmap = New-Object System.Drawing.Bitmap(
		$Width,
		$Height
	)

	$graphics = [System.Drawing.Graphics]::FromImage($bitmap)

	try {
		$graphics.CopyFromScreen(
			$X,
			$Y,
			0,
			0,
			(New-Object System.Drawing.Size($Width, $Height))
		)

		$bitmap.Save(
			$Path,
			[System.Drawing.Imaging.ImageFormat]::Png
		)
	}
	finally {
		$graphics.Dispose()
		$bitmap.Dispose()
	}
}

$global:$timeBase = Get-Date -Format "yyyyMMddHHmmss"

$screen = [System.Windows.Forms.Screen]::PrimaryScreen
$bounds = $screen.Bounds

Capture-Screen `
    $bounds.X `
    $bounds.Y `
    $bounds.Width `
    $bounds.Height `
    "C:\Temp\full.png"


begin {
	Add-Type -AssemblyName System.Drawing,  Sytem.Windows.Forms
	$jpegCodec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() |
		Where-Object { $_.FormatDescription -eq "JPEG" }
}

process {
	Start-Sleep -Milliseconds 250
	[Windows.Form.Sendkeys]::SendWait("%PrtSc")
	Start-Sleep -Milliseconds 250
	$bitmap = [Windows.Form.Clipboard]::GetImage()
	$ep = New-Object Drawing.Imaging.EncoderParameters
	$ep.Param[0] =New-Object Drawing.Imaging.EncoderParameter [System.Drawing.Imaging.Encoder]::Quality, [long]100)
	$cupture_time = (Get-Date).ToString("yyyyMMddHHmmss")
	$c = 0
	While (Test-Path "${screenCapturePath}_${c}.jpg") {
		$c++
	}
	$bitmap.Save("${screenCapturePath}_${c}.jpg", $jpegCodec, $ep)
}

