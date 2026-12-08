@echo off
setlocal
set "compiler=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "src=%~dp0src"
set "app=%~dp0OutlookMailTicker.exe"

if not exist "%compiler%" goto no_compiler
"%compiler%" /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /out:"%app%" ^
 /win32icon:"%src%\Ticker.ico" /win32manifest:"%src%\Ticker.manifest" ^
 /resource:"%src%\Ticker.ico",OutlookMailTicker.Ticker.ico ^
 /resource:"%src%\Tray.ico",OutlookMailTicker.Tray.ico ^
 /resource:"%src%\Wing0.ico",OutlookMailTicker.Wing0.ico ^
 /resource:"%src%\Wing2.ico",OutlookMailTicker.Wing2.ico /resource:"%src%\Wing3.ico",OutlookMailTicker.Wing3.ico ^
 /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll ^
 "%src%\Ticker.cs" "%src%\TickerWindow.cs" "%src%\TickerLayout.cs" ^
 "%src%\LayeredSurface.cs" "%src%\MailMarquee.cs" "%src%\OutlookReader.cs" ^
 "%src%\TickerOptions.cs" "%src%\TickerSettingsDialog.cs" "%src%\UnreadWindow.cs" ^
 "%src%\OutlookLifecycle.cs" "%src%\OutlookLaunchPolicy.cs" "%src%\TrayMailAnimation.cs"
if errorlevel 1 goto failed
echo Built OutlookMailTicker.exe
pause
exit /b 0

:no_compiler
echo The Windows .NET Framework 64-bit C# compiler was not found.
pause
exit /b 1

:failed
echo Could not build OutlookMailTicker.exe. Exit the ticker before rebuilding.
pause
exit /b 1
