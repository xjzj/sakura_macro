
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public class MouseUtil
{
	[DllImport("user32.dll")]
	public static extern void mouse_event(
		uint dwFlags,
		uint dx,
		uint dy,
		uint dwData,
		UIntPtr dwExtraInfo
	);
}

public class Win32
{
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    public static extern int GetWindowText(
        IntPtr hWnd,
        StringBuilder lpString,
        int nMaxCount
    );

    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(
        IntPtr hWnd,
        out RECT rect
    );
    
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr FindWindow(
        string lpClassName,
        string lpWindowName
    );

    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}

"@

function MouseLeftClick(){
	[MouseUtil]::mouse_event( 0x0002, 0, 0, 0, [UIntPtr]::Zero  ) # Left Down
	[MouseUtil]::mouse_event( 0x0004, 0, 0, 0, [UIntPtr]::Zero  ) # Left Up
}
function MouseMove
{
	param(
		[PSCustomObject]$pos,
		[bool]$dialog_flg=$False
	)

	if($dialog_flg){
		$hWnd = [Win32]::GetForegroundWindow()
		$rect = New-Object Win32+RECT
		
		[Win32]::GetWindowRect($hWnd, [ref]$rect)
		
		$pos.x += $rect.Left
		$pos.y += $rect.Top
	}

	Write-Host "MouseMove $($pos.x),$($pos.y)"
	[System.Windows.Forms.Cursor]::Position = [System.Drawing.Point]::new($pos.x,$pos.y)
	Start-Sleep -Milliseconds 100
}
function MouseOneClick($pos)
{
	MouseMove $pos
	MouseLeftClick
}
##-----------------------------------------------------------------------------------------
$global:fomatted_date_hh = (Get-Date).ToString("yyyyMMddHH")
$global:fomatted_date_mm_ss = (Get-Date).ToString("mmss")
$global:picCapturePathBase = "$PSScriptRoot\get_bmp_${fomatted_date_hh}\${fomatted_date_mm_ss}"
mkdir ${picCapturePathBase}

$logPath = "${picCapturePathBase}\log_${fomatted_date_mm_ss}.log"


##-----------------------------------------------------------------------------------------
$code="!#$%&()<>ABCDEFGHIJKLMNOPQRSTUVWXYZ_abcdefghijklmnopqrstuvwxyz{}~"
$code_len = $code.Length - 1
$code_lst=$code.ToCharArray()
$code_map=@{}
for( $i=0;  $i -lt $code.Length ; $i++ )
{
	$key = $code[$i]
	$code_map[$key]=$i
}

function Get-PicSig($bmp)
{
	$org = ""
	for($y=0;$y -lt $bmp.Height; $y++) {
		for($x=0;$x -lt $bmp.Width; $x++) {
			$c = $bmp.GetPixel($x, $y)
			$index=[int](($c.R + $c.G+ $c.B)*$code_len/(256*3))
			#Write-Host "$index=$index  R=$($c.R) G=$($c.G) B=$($c.B)"
			$char = $code[$index]
			$org += $char
		}
	}

	Add-Content $logPath "org=$org"
	return $org
}

function CompressBmpSig($str)
{
	$sigv1=""
	$cnt=0
	$char_old=$str[0]
	for($i=1;$i -lt $str.Length; $i++) {
		$char = $str[$i]
		if( $char -ceq $char_old) {
			$cnt++
		}
		else {
			$sigv1 += $char_old
			if( $cnt -ne 0){
				$sigv1 += $cnt
				$cnt=0
			}
			
		}
		$char_old=$char
	}
	$sigv1 += $char_old
	if( $cnt -ne 0){
		$sigv1 +=$cnt
	}
	Write-Host "CompressBmpSig sigv1=$sigv1"
	Add-Content $logPath "CompressBmpSig  sigv1=$sigv1"
	
	$arr=@()
	function repeat_chk($pos, $len)
	{
		$ret = $False
		$remian = $sigv1.Length - $pos
		if(  $remian -ge $len  -and  $pos -ge $len  ){
			#Add-Content $logPath "remian=$remian"
			#Add-Content $logPath "len=$len"
			#Add-Content $logPath "pos=$pos"
			$ret = $True
			$before=$pos - $len
			for($j=0; $j -lt $len; $j++ )
			{
				$a=$sigv1[($before + $j)]
				$b=$sigv1[($pos + $j)]
				if( $a -ceq $b ) {
				}
				else{
					$ret = $False
					break
				}
			}
			if( $ret) {
				$obj=@{
					pos = $pos
					len = $len
				}
				Set-Variable -Name i -Value ($i + $len - 1) -Scope 1
				Set-Variable -Name arr -Value ($arr + $obj) -Scope 1
			}
			# Add-Content $logPath "ret=$ret  remian=[$remian]   len=[$len]   pos=[$pos]"
			
		}
		return $ret
	}
	for($i=0;$i -lt $sigv1.Length; $i++) {
		if(  repeat_chk  $i  2 ) {}
		elseif(  repeat_chk  $i  3 ) {}
		elseif(  repeat_chk  $i  4 ) {}
		elseif(  repeat_chk  $i  5 ) {}
		elseif(  repeat_chk  $i  6 ) {}
		elseif(  repeat_chk  $i  7 ) {}
		elseif(  repeat_chk  $i  8 ) {}
		elseif(  repeat_chk  $i  9 ) {}
		elseif(  repeat_chk  $i  10 ) {}
		elseif(  repeat_chk  $i  11 ) {}
		elseif(  repeat_chk  $i  12 ) {}
		elseif(  repeat_chk  $i  13 ) {}
		elseif(  repeat_chk  $i  14 ) {}
		elseif(  repeat_chk  $i  15 ) {}
		elseif(  repeat_chk  $i  16 ) {}
		elseif(  repeat_chk  $i  17 ) {}
		elseif(  repeat_chk  $i  18 ) {}
		elseif(  repeat_chk  $i  19 ) {}
		elseif(  repeat_chk  $i  20 ) {}
		elseif(  repeat_chk  $i  21 ) {}
		elseif(  repeat_chk  $i  22 ) {}
		elseif(  repeat_chk  $i  23 ) {}
		elseif(  repeat_chk  $i  24 ) {}
		elseif(  repeat_chk  $i  25 ) {}
		elseif(  repeat_chk  $i  26 ) {}
		elseif(  repeat_chk  $i  27 ) {}
		elseif(  repeat_chk  $i  28 ) {}
		elseif(  repeat_chk  $i  29 ) {}
		elseif(  repeat_chk  $i  30 ) {}
		elseif(  repeat_chk  $i  31 ) {}
		elseif(  repeat_chk  $i  32 ) {}
		elseif(  repeat_chk  $i  33 ) {}
		elseif(  repeat_chk  $i  34 ) {}
		elseif(  repeat_chk  $i  35 ) {}
		elseif(  repeat_chk  $i  36 ) {}
		elseif(  repeat_chk  $i  37 ) {}
		elseif(  repeat_chk  $i  38 ) {}
		elseif(  repeat_chk  $i  39 ) {}
		else{
			$arr += [string]$sigv1[$i]
		}
	}
	
	$len=0
	$cnt=0
	$sigv2 = ""
	foreach( $it in $arr) {
		# Write-Host "it.GetType().Name=$($it.GetType().Name)"
		# Add-Content $logPath "it.GetType().Name=$($it.GetType().Name)"
		if ($it -is [string]) {
			if( -not $len -eq 0 ) {
				# Add-Content $logPath " it=[$it]    len=[$len]   cnt=[$cnt]"
				$sigv2 += "[" + $len + "," + $cnt + "]"
				$len=0
				$cnt=0
			}
			$sigv2 += $it
		}
		elseif ($it -is [hashtable]) {
			# Add-Content $logPath " len=[$len]   cnt=[$cnt]"
			if( $len -eq 0 ) {
				$len = $it.len
				$cnt=1
			}
			else{
				if($it.len -eq $len){
					$cnt++
				}
				else{
					$sigv2 += "[" + $len + "," + $cnt + "]"
					$len = $it.len
					$cnt=1
				}
			}
		}
	}
	Write-Host "CompressBmpSig  sigv2=$sigv2"
	Add-Content $logPath "CompressBmpSig  sigv2=$sigv2"
	return $sigv2
}

function DcompressBmpSig($sig)
{
	$flg=0
	$pos=0
	$len=0
	$cnt=0
	$num=""
	
	# $sb = New-Object System.Text.StringBuilder($sig)
	$sb = [System.Text.StringBuilder]::new($sig)
	for($i=0;$i -lt $sb.Length; $i++) {
		$char = [string]$sb[$i]
		if(  $char  -eq   "["   ){
			$pos=$i
			$flg=1
		}
		elseif(  $char  -eq   ","   ){
			$flg=2
			$len=[int]$num 
			$num=""
		}
		elseif(  $char  -eq   "]"   ){
			$cnt=[int]$num 
			$reapt = $sb.ToString($pos-$len , $len)
			[void]$sb.Remove($pos, ($i - $pos+1) )
			[void]$sb.Insert($pos, $reapt  * $cnt )
			$flg=0
			$num=""
		}
		elseif( $flg  -gt 0  -and [char]::IsDigit($char)   ){
			$num += $char
		}
	}
	
	$sigv1 = $sb.ToString()
	Write-Host "DcompressBmpSig sigv1=$sigv1"
	Add-Content $logPath "DcompressBmpSig  sigv1=$sigv1"
	
	$flg=0
	$num=""
	$bak=""
	$org_sig=""
	for($i=0;$i -lt $sigv1.Length; $i++) {
		$char = [string]$sigv1[$i]
		if( [char]::IsDigit($char)   ){
			$num += $char
			$flg=1
		}
		else{
			if( $flg -eq 1 ){
				$len=[int]$num
				$org_sig += $bak*$len
				# Add-Content $logPath "i=$i  bak=[$bak]  len=[$len]"
			}
			$flg=2
			$bak=$char
			$org_sig += $char
			$num=""
		}
	}

	if( $flg -eq 1 ){
		$len=[int]$num
		$org_sig += $bak*$len
	}

	Write-Host "DcompressBmpSig org_sig=$org_sig"
	Add-Content $logPath "DcompressBmpSig  org_sig=$org_sig"
	return $org_sig
}


#org=yyyyyyyyyyyyyyyyyyyyyyyy!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyyyyyyyyyyyy
#sigv1=y23!5(ny4vLny4vLn!5(ny4vLny4vLn!5(ny4vLny4vLn!5(ny4vLny15
#sigv2=y23!5(ny4vL[14,1][14,2](ny4vLny15

$org="yyyyyyyyyyyyyyyyyyyyyyyy!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyvLn!!!!!!(nyyyyyvLnyyyyyyyyyyyyyyyy"
Add-Content $logPath "org=$org"
$sig= CompressBmpSig $org
Add-Content $logPath "sig=$sig"

$org_sig= DcompressBmpSig $sig
Add-Content $logPath "org_sig=$org_sig"




