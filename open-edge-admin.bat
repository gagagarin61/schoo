@echo off
setlocal

rem ===========================================================
rem  Microsoft Edge を「管理者権限」で起動し、指定 URL を開く
rem  使い方:
rem    open-edge-admin.bat                 ... 既定の URL を開く
rem    open-edge-admin.bat https://...     ... 引数の URL を開く
rem ===========================================================

rem ----- 開きたいリンク（必要に応じて書き換えてください） -----
set "URL=https://schoo.jp/"

rem 引数で URL が渡された場合はそちらを優先
if not "%~1"=="" set "URL=%~1"

rem ----- 管理者権限かどうかを確認 -----
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo 管理者権限へ昇格します...
    rem PowerShell で自分自身を「管理者として実行」で再起動し、URL を引き継ぐ
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '%URL%' -Verb RunAs"
    exit /b
)

rem ----- ここからは管理者権限で実行されている -----
echo 管理者権限で Microsoft Edge を起動します。
echo URL: %URL%

rem Edge の実行ファイルを探す（64bit / 32bit 両対応）
set "EDGE="
if exist "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe" set "EDGE=%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"
if exist "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"      set "EDGE=%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"

if defined EDGE (
    start "" "%EDGE%" "%URL%"
) else (
    rem 実行ファイルが見つからない場合は既定の関連付け経由で起動を試みる
    start "" msedge "%URL%"
)

endlocal
