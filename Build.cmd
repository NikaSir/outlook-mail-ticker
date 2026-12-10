@echo off
setlocal
set "compiler=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "compilerArguments="
set "framework="
set "runtimeReference="
set "src=%~dp0src"
set "app=%~dp0OutlookMailTicker.exe"

if /i not "%~1"=="--ci" goto compile
set "compiler=%~2"
if not exist "%~3" goto no_compiler
set compilerArguments="%~3" /noconfig /nostdlib+ /langversion:5 /deterministic+ /pathmap:"%src%=/_/src"
set "framework=%ProgramFiles(x86)%\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8\"
if not exist "%framework%mscorlib.dll" goto no_framework
set runtimeReference=/reference:"%framework%mscorlib.dll"

:compile
if not exist "%compiler%" goto no_compiler
"%compiler%" %compilerArguments% /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /out:"%app%" ^
 /win32icon:"%src%\Ticker.ico" /win32manifest:"%src%\Ticker.manifest" ^
 /resource:"%src%\Ticker.ico",OutlookMailTicker.Ticker.ico ^
 /resource:"%src%\TrayEnvelope.ico",OutlookMailTicker.TrayEnvelope.ico ^
 /resource:"%src%\TrayUnread.ico",OutlookMailTicker.TrayUnread.ico ^
 /resource:"%src%\TrayPulse.ico",OutlookMailTicker.TrayPulse.ico ^
 %runtimeReference% /reference:"%framework%System.dll" /reference:"%framework%System.Core.dll" ^
 /reference:"%framework%System.Drawing.dll" /reference:"%framework%System.Windows.Forms.dll" ^
 /reference:"%framework%Microsoft.CSharp.dll" ^
 "%src%\Ticker.cs" "%src%\TickerWindow.cs" "%src%\TickerLayout.cs" ^
 "%src%\LayeredSurface.cs" "%src%\MailMarquee.cs" "%src%\OutlookReader.cs" ^
 "%src%\TickerOptions.cs" "%src%\TickerSettingsDialog.cs" "%src%\TickerSettingsDialog.Chrome.cs" ^
 "%src%\NikaSSettingsControls.cs" "%src%\NikaSSettingsTabs.cs" "%src%\UnreadWindow.cs" ^
 "%src%\OutlookLifecycle.cs" "%src%\OutlookLaunchPolicy.cs" "%src%\TrayMailAnimation.cs"
if errorlevel 1 goto failed
echo Built OutlookMailTicker.exe
if /i not "%~1"=="--ci" pause
exit /b 0

:no_compiler
echo The 64-bit C# compiler was not found.
if /i not "%~1"=="--ci" pause
exit /b 1

:no_framework
echo The .NET Framework 4.8 reference assemblies were not found.
exit /b 1

:failed
echo Could not build OutlookMailTicker.exe. Exit the ticker before rebuilding.
if /i not "%~1"=="--ci" pause
exit /b 1
