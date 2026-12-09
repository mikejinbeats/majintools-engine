# MajinTools engine

This is the source code of the offline engine used by MajinTools, the desktop app by MajinCode
(https://majincode.com). The engine is a local server that runs on your own computer, and the MajinTools
app uses it to process files: PDF, documents, images, audio, video, ebooks and voices.

It is published because some components it uses are under the GNU AGPL and GPL licences, including
PyMuPDF, EbookLib, mobi and piper-tts. The engine is licensed under the
**GNU Affero General Public License v3.0**. See [LICENSE](LICENSE).

The MajinTools desktop app (its interface and licensing) is a separate program and is not part of this
repository.

## Files

| File | What it is |
|---|---|
| `server.py` | The engine (FastAPI server) |
| `majin_offline.py` | Offline helpers: AI models, voices and translation from local folders |
| `requirements.txt` | Python packages, in the versions shipped with MajinTools |
| `build_engine.ps1` | Builds `dist/majin_engine/majin_engine.exe` with PyInstaller |

## Build (Windows, Python 3.14)

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
powershell -ExecutionPolicy Bypass -File build_engine.ps1
```

AI models, voices and translation models are not included. They are published by their authors under
their own licences, which are listed in `THIRD_PARTY_NOTICES.txt` in the MajinTools installation folder.
The engine reads them from the folder set in the `MAJIN_ENGINE_DATA` environment variable.

## Contact

contact@majincode.com
