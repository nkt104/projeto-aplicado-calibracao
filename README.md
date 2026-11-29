# AV4 — Calibração de dispositivos

Maria Claudia Cabral da Silva · Projeto Aplicado I · 2026.2

Este repositório reúne a implementação e a documentação da AV4. O programa importa a aba padronizada `Medicoes`, grava no SQLite e gera relatórios demonstrativos com resultado de aprovação. Os dados incluídos são sintéticos.

## Execução

Instale Python 3.10 ou superior, `openpyxl` e `reportlab`, e execute `python 07_gerador_certificado.py`. Selecione a planilha `Entrada_Modelo.xlsx`. Para gerar o executável no Windows, instale `pyinstaller` e execute `build.ps1`.

O manual detalhado está em [08_mvp_final_manual.pdf](08_mvp_final_manual.pdf). O executável e resultados de exemplo acompanham o ZIP de entrega.

## Limites

A importação exige planilha padronizada e não lê diretamente os arquivos operacionais da Schulz. A decisão usa uma regra didática sem incerteza; os PDFs não são certificados oficiais. A validação metrológica, a rastreabilidade e a homologação pela empresa permanecem necessárias. O roteiro original também solicita as entregas AV1 a AV4 em um repositório; este repositório contém somente AV4 conforme solicitado.
