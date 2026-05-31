$projectRoot = "C:\Users\anoop\PycharmProjects\PythonProject\globalmedlife"
$pythonExe = "C:\Users\anoop\PycharmProjects\PythonProject\.venv\Scripts\python.exe"
$homeUrl = "http://127.0.0.1:8000/"

Start-Process $homeUrl
Set-Location $projectRoot
& $pythonExe manage.py runserver
