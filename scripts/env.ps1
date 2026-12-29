# Dot-source this in PowerShell: keeps all caches and temp files off C:.
$env:UV_CACHE_DIR='D:\uv-cache'; $env:TEMP='D:\unsheet-data\tmp'; $env:TMP=$env:TEMP
$env:PLAYWRIGHT_BROWSERS_PATH='D:\unsheet-data\browsers'; $env:npm_config_cache='D:\unsheet-data\npm-cache'
$env:UV_PYTHON_DOWNLOADS='never'; $env:PYTHONUTF8='1'; $env:UNSHEET_DATA='D:\unsheet-data'
