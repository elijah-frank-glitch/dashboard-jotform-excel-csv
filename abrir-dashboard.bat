@echo off
setlocal
title Dashboard Jotform CSV Excel

cd /d "%~dp0"

where node >nul 2>nul
if errorlevel 1 (
  echo.
  echo No se encontro Node.js en este equipo.
  echo.
  echo Para usar el dashboard recomendado, instala Node.js LTS desde:
  echo https://nodejs.org/
  echo.
  echo Mientras tanto, puedes abrir index.html manualmente,
  echo pero el archivo base de Excel podria no cargarse automaticamente.
  echo.
  pause
  exit /b 1
)

echo.
echo Iniciando dashboard local...
echo URL: http://127.0.0.1:5173
echo.
echo Mantén esta ventana abierta mientras uses el dashboard.
echo Para cerrar el dashboard, presiona Ctrl+C en esta ventana.
echo.

start "" "http://127.0.0.1:5173"
node server.mjs

pause
