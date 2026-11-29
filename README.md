# AV4 — Calibração de dispositivos

Maria Claudia Cabral da Silva · Projeto Aplicado I · 2026.2

A aplicação lê a aba `Report` da planilha da UC ou a aba `Medicoes` do modelo, registra as medições em SQLite e gera relatórios em PDF.

## Uso

1. Abra `dist/Schulz_Calibracao/Schulz_Calibracao.exe`.
2. Selecione `Registro_MMC_UC.xlsx`. Informe evento, TAG, técnico e solicitante.
3. Abra a pasta `Resultados_MVP`, criada junto à planilha.

O relatório da UC associa as linhas 14–27 às linhas 29–42, preservando as duas leituras por característica. O erro é a média das leituras menos o valor nominal. O resultado é aprovado quando o erro está entre as tolerâncias informadas, inclusive nos limites.

## Arquivos

- `07_gerador_certificado.py`: interface, importação e emissão de PDF.
- `04_classes.py` e `03_banco.sql`: domínio e estrutura SQLite.
- `Registro_MMC_UC.xlsx`: planilha da atividade.
- `Resultados_UC/`: relatório gerado com a planilha da UC e identificação de exemplo.
- `08_mvp_final_manual.pdf`: documentação e manual de uso.
- `test_av4.py`: testes; `build.ps1`: geração do executável.

Para executar pelo código, instale Python 3.10+, `openpyxl` e `reportlab`, e execute `python 07_gerador_certificado.py`. Para gerar o executável, instale também `pyinstaller` e execute `./build.ps1` no PowerShell.

A classificação segue a regra da AV3; a incerteza de medição não entra no cálculo. O PDF é um resultado de simulação.

Repositório: https://github.com/nkt104/projeto-aplicado-calibracao
