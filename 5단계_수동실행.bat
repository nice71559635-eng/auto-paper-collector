@echo off
title Paper Collector - Stage 5 (Browser Download)
cd /d "%~dp0"
echo ============================================================
echo  Stage 5 - Final PDF download using a real Chrome window
echo ------------------------------------------------------------
echo  A Chrome window will open. If a CAPTCHA or a manual
echo  download appears, handle it in that Chrome window,
echo  then come back HERE and press Enter.
echo  To skip one paper, type  s  and press Enter.
echo ============================================================
echo.
python download_oa_pdf_generic.py
echo.
echo Done. You can close this window.
pause
