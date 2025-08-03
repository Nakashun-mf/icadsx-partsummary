@echo off
setlocal

rem ユーザー入力
set /p COMPILE_MODE=まとめて:1 個別:2 を入力してください（1 or 2）:
set /p SHOW_CONSOLE=ターミナル表示あり:1 なし:0 を入力してください（0 or 1）:

rem コンパイラのパス
set VBC="C:\Windows\Microsoft.NET\Framework64\v4.0.30319\vbc"

rem ICADOLEA DLLのパス
set ICADOLEA_LIB="C:\ICADSX\HELP\Interop.ICADOLEA.dll"

rem コンパイル実行
if "%COMPILE_MODE%"=="1" (
    rem まとめてコンパイル
    if "%SHOW_CONSOLE%"=="1" (
        %VBC% *.vb ^
            /reference:%ICADOLEA_LIB%
    ) else (
        %VBC% /target:winexe *.vb ^
            /reference:System.Windows.Forms.dll ^
            /reference:System.Drawing.dll ^
            /reference:%ICADOLEA_LIB%
    )
) else if "%COMPILE_MODE%"=="2" (
    rem 個別コンパイル
    for %%F in (*.vb) do (
        if "%SHOW_CONSOLE%"=="1" (
            %VBC% "%%F" ^
                /reference:%ICADOLEA_LIB%
        ) else (
            %VBC% /target:winexe "%%F" ^
                /reference:System.Windows.Forms.dll ^
                /reference:System.Drawing.dll ^
                /reference:%ICADOLEA_LIB%
        )
    )
) else (
    echo 無効な入力です。
)

pause
endlocal