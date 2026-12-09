@echo off
title Enviar notas fiscais (Downloads) para o painel na nuvem
cd /d "%~dp0correios-auto"
python enviar_notas.py
pause
