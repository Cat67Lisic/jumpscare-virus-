Option Explicit

Dim objShell, objFS, strHTAPath, strMP3Path

' Инициализация объектов
Set objShell = CreateObject("WScript.Shell")
Set objFS = CreateObject("Scripting.FileSystemObject")

' Пути к файлам (настройте под свою систему)
strHTAPath = "screem.hta"  ' Замените на реальный путь
strMP3Path = "Scream3.mp3"  ' Замените на реальный путь


' Проверка существования файлов
If Not objFS.FileExists(strHTAPath) Then
    WScript.Echo "Ошибка: файл screem.hta не найден по пути: " & strHTAPath
    WScript.Quit
End If

If Not objFS.FileExists(strMP3Path) Then
    WScript.Echo "Ошибка: файл Scream3.mp3 не найден по пути: " & strMP3Path
    WScript.Quit
End If

' Запуск HTA в видимом окне (параметр 1)
objShell.Run "mshta.exe """ & strHTAPath & """", 1, False

' Бесконечное воспроизведение MP3
Do
    PlayMP3 strMP3Path
    ' Короткая пауза перед повторным запуском (избегает перегрузки)
    WScript.Sleep 100
Loop

' Функция воспроизведения MP3 через Windows Media Player (скрыто)
Sub PlayMP3(filePath)
    Dim wmp
    Set wmp = CreateObject("WMPlayer.OCX")
    wmp.settings.autoStart = True
    wmp.settings.volume = 100  ' Максимальная громкость
    wmp.URL = filePath

    ' Ожидание завершения воспроизведения (с проверкой каждые 500 мс)
    Do While wmp.playState <> 1  ' 1 = Stopped
        WScript.Sleep 500
    Loop

    Set wmp = Nothing
End Sub
