@echo off
setlocal

echo ================================
echo   CCQ - ASSEMBLAGE V5.1 PREMIUM
echo ================================
echo.

py -m pip install python-docx docxcompose lxml
if errorlevel 1 goto :error

if not exist sortie mkdir sortie

py merge_livre_docx_v5_1_premium.py ^
  --v2 assemblage_v2_BACK.zip ^
  --v3 assemblage_v3_14_04_2026.zip ^
  --output sortie\CCQ-Livre-v5_1-premium-A5.docx ^
  --manifest sortie\ccq_manifest_v5_1.json ^
  --toc-mode chapter-only ^
  --body-chapter-heading chapter-and-title ^
  --font-name Garamond

if errorlevel 1 goto :error

echo.
echo [OK] Production terminee.
echo Fichier : sortie\CCQ-Livre-v5_1-premium-A5.docx
pause
exit /b 0

:error
echo.
echo [ERREUR] Echec pendant la construction du livre.
pause
exit /b 1
