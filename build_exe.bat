@echo off
chcp 65001 >nul
echo ===================================================
echo   بناء ملف EXE لتطبيق إحصائيات UDS - EPSP Batna
echo   مع الرسوم البيانية + PowerPoint + Genisi 5 Nexus
echo ===================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [خطأ] لم يتم العثور على Python! يرجى تثبيت Python 3.10+ من python.org مع تفعيل "Add Python to PATH".
    pause
    exit /b 1
)

echo [1/3] تثبيت المكتبات المطلوبة...
pip install --upgrade openpyxl pyinstaller huggingface_hub matplotlib python-pptx gradio_client pillow

echo.
echo [2/3] تحويل التطبيق إلى ملف EXE واحد مستقل...
pyinstaller --noconfirm --onefile --windowed ^
  --name "Bilan_UDS_App" ^
  --add-data "BILAN uds 2026-2027 nouveau .xlsx;." ^
  --add-data "BILAN_DSS_ACTIVITES_TEMPLATE.xlsx;." ^
  --add-data "hf_config.json;." ^
  --hidden-import psychologie_manager ^
  --hidden-import dss_manager ^
  --hidden-import cloud_sync ^
  --hidden-import analytics_engine ^
  --hidden-import ai_assistant ^
  --hidden-import huggingface_hub ^
  --hidden-import matplotlib ^
  --hidden-import pptx ^
  --hidden-import gradio_client ^
  --hidden-import PIL ^
  app_gui.py

echo.
if exist "dist\Bilan_UDS_App.exe" (
    echo [3/3] تم بنجاح! ستجد التطبيق هنا:
    echo       dist\Bilan_UDS_App.exe
) else (
    echo [خطأ] فشل إنشاء ملف EXE. راجع الرسائل أعلاه.
)
pause
