# kill_streamlit_silent.ps1
# Тихое завершение всех процессов Streamlit без вывода и без паузы

Get-Process | Where-Object { $_.ProcessName -like "*streamlit*" } | ForEach-Object {
    Stop-Process -Id $_.Id -Force
}
