# Builds the MajinTools offline engine (dist/majin_engine/majin_engine.exe)
#   pip install -r requirements.txt
#   powershell -ExecutionPolicy Bypass -File build_engine.ps1
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$collect = @('piper', 'faster_whisper', 'rembg', 'langdetect', 'docx', 'pptx', 'reportlab', 'pymupdf', 'pymupdf4llm',
             'pdf2docx', 'ctranslate2', 'onnxruntime', 'pillow_heif', 'sentencepiece', 'ebooklib', 'mobi', 'imagequant',
             'pikepdf', 'pdfplumber', 'openpyxl', 'img2pdf', 'docx2pdf', 'pymatting')
$args = @('--noconfirm', '--clean', '--onedir', '--name', 'majin_engine', '--console',
          '--distpath', 'dist', '--workpath', 'build', '--specpath', 'build',
          '--paths', $PSScriptRoot,
          '--hidden-import', 'majin_offline',
          '--hidden-import', 'uvicorn.logging', '--hidden-import', 'uvicorn.loops.auto',
          '--hidden-import', 'uvicorn.protocols.http.auto', '--hidden-import', 'uvicorn.protocols.websockets.auto',
          '--hidden-import', 'uvicorn.lifespan.on', '--hidden-import', 'pythoncom', '--hidden-import', 'win32com.client',
          '--exclude-module', 'torch', '--exclude-module', 'tensorflow', '--exclude-module', 'matplotlib',
          '--exclude-module', 'tkinter', '--exclude-module', 'yt_dlp', '--exclude-module', 'spotdl',
          '--exclude-module', 'edge_tts', '--exclude-module', 'gtts', '--exclude-module', 'playwright',
          '--exclude-module', 'deep_translator', '--exclude-module', 'speech_recognition', '--exclude-module', 'IPython')
foreach ($c in $collect) { $args += @('--collect-all', $c) }
$args += 'server.py'

& .\.venv\Scripts\python.exe -m PyInstaller @args
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }
Write-Host "ENGINE_BUILD_OK"
