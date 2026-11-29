# AV4 — Calibração de dispositivos

Maria Claudia Cabral da Silva · Projeto Aplicado I · 2026.2

A aplicação lê a aba `Report` da planilha de simulação da UC ou a entrada padronizada `Medicoes`, grava no SQLite e gera relatórios de resultado.

## Execução

Instale Python 3.10 ou superior, `openpyxl` e `reportlab`, e execute `python 07_gerador_certificado.py`. Para a aba Report, informe evento, TAG, técnico e solicitante. No Windows, o script `build.ps1` gera o executável com PyInstaller. Consulte [o manual](08_mvp_final_manual.pdf).

As 14 características da planilha de simulação foram processadas em um teste, com identificação de exemplo. O critério reproduz a regra da AV3 e não considera incerteza; a identificação do padrão e as divergências de desvio requerem conferência.
