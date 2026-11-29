# AV4 — MVP integrado e manual do usuário

**Maria Claudia Cabral da Silva**  
Projeto Aplicado I · 2026.2 · Empresa parceira: Schulz S.A.

## 1. Escopo desta versão

Esta entrega integra o esquema SQLite e o domínio iniciados na AV2 e AV3 a um fluxo de importação de planilha, saneamento, consulta relacional, cálculo do resultado e geração de relatórios PDF. A interface permite selecionar a planilha e informa quantas linhas foram importadas e quais relatórios foram produzidos.

Os PDFs de exemplo e os registros da planilha incluída são sintéticos. O arquivo é identificado nos próprios relatórios como **relatório demonstrativo do MVP acadêmico**, não como certificado metrológico oficial.

## 2. Arquitetura final

```mermaid
flowchart LR
  A[Planilha XLSX no formato Medicoes] --> B[Leitura e saneamento]
  B --> C{Campos e números válidos?}
  C -- não --> E[Interromper e informar a linha]
  C -- sim --> D[Controle SHA-256 e transação]
  D --> F[(SQLite: tecnico, equipamento, medicao)]
  F --> G[Consulta JOIN por evento]
  G --> H[Erro = média - nominal]
  H --> I[APROVADO / REPROVADO]
  I --> J[Relatório PDF demonstrativo]
```

`07_gerador_certificado.py` coordena interface, ETL e emissão. `04_classes.py` reaproveita as classes imutáveis e o acesso a dados da AV3; `03_banco.sql` define as tabelas e integridade referencial. A consulta final reúne medição, equipamento, técnico e solicitante por `JOIN`. As escritas usam parâmetros SQL e transações.

## 3. Entrada, saneamento e cálculo

A aba de entrada deve se chamar `Medicoes`, com uma linha por característica e as colunas abaixo, exatamente como em `Entrada_Modelo.xlsx`:

| Grupo | Colunas |
|---|---|
| Evento e equipamento | `codigo_evento`, `tag`, `denominacao`, `fabricante`, `codigo_origem` |
| Pessoas | `tecnico`, `matricula_tecnico`, `solicitante`, `setor_solicitante` |
| Ensaio | `parametro`, `valor_nominal_mm`, `tolerancia_inferior_mm`, `tolerancia_superior_mm`, `medida_1_mm`, `medida_2_mm`, `origem_registro` |

Espaços repetidos são reduzidos, espaços das extremidades removidos e caracteres de controle descartados. Textos obrigatórios vazios, valores numéricos ausentes ou não finitos e afastamentos invertidos são rejeitados com indicação da linha. Valores opcionais vazios são armazenados como nulos. Leituras iguais são preservadas; não há deduplicação por valor. O SHA-256 impede reprocessar exatamente o mesmo arquivo. Se outro arquivo já tiver o mesmo evento e parâmetro, a transação é revertida para revisão manual, sem sobrescrever o registro.

O MVP usa a convenção didática da AV3: média aritmética das duas leituras; erro igual à média menos o nominal; aprovado se o erro estiver dentro dos afastamentos inclusivos. O status documental do banco permanece separado do resultado calculado.

## 4. Manual de uso

1. Abra `Schulz_Calibracao.exe` após o build ou inicie `python 07_gerador_certificado.py` no ambiente com as dependências instaladas.
2. Selecione um arquivo `.xlsx` ou `.xlsm` contendo a aba e os cabeçalhos do modelo.
3. Aguarde a mensagem de processamento. Em caso de erro, confira a linha e corrija a planilha antes de tentar novamente.
4. Na pasta da planilha, localize `schulz_calibracao.sqlite` e a pasta `Resultados_MVP`.
5. Abra o PDF do evento e confira identificação, leituras, média, erro, faixa e resultado antes de qualquer decisão.

O primeiro processamento importa linhas válidas e gera um PDF por evento. Repetir o mesmo arquivo é seguro e não insere novamente as medições. Arquivos diferentes com evento/parâmetro já cadastrado são retidos para conferência.

## 5. Build e execução

Ambiente de desenvolvimento: Windows, Python 3.10 ou superior e pacotes `openpyxl`, `reportlab` e `pyinstaller`. Instale as dependências no ambiente Python escolhido; em seguida, abra PowerShell nesta pasta e execute:

```powershell
.\build.ps1
```

O script produz `dist\Schulz_Calibracao\Schulz_Calibracao.exe` em modo de pasta, incluindo o interpretador e as dependências. O pacote contém o script reproduzível do build e o binário gerado; a validação funcional executou esse binário com a planilha sintética no ambiente de preparação.

Para execução pelo fonte:

```powershell
python 07_gerador_certificado.py --modelo Entrada_Modelo.xlsx
python 07_gerador_certificado.py --importar Entrada_Modelo.xlsx --banco demonstracao.sqlite --saida Resultados_MVP
```

## 6. Plano e resultados de teste

| Caso | Verificação | Resultado observado |
|---|---|---|
| T01 | Gera planilha de demonstração; importa dois eventos e emite relatórios de ambos | Aprovado: um evento `APROVADO` e um `REPROVADO`; dois PDFs criados |
| T02 | Reprocessa o mesmo arquivo | Aprovado: SHA-256 reconhecido; nenhuma linha adicional |
| T03 | Colide em evento/parâmetro por um arquivo diferente | Aprovado: erro informado e transação desfeita sem sobrescrita |
| T04 | Texto obrigatório vazio e tolerâncias invertidas | Aprovado: entradas rejeitadas |
| T05 | Executa o arquivo empacotado na planilha sintética | Aprovado: dois eventos importados e PDFs de ambos gerados |

Os quatro testes automatizados de `test_av4.py` passaram em banco temporário. O executável empacotado também processou a planilha sintética e gerou os dois relatórios. A planilha de demonstração usa nominal 10,000 mm e faixa de erro de −0,050 mm a +0,050 mm. O evento `DEMO-APROVADO` tem leituras 10,020 e 10,040 mm, erro +0,030 mm. O evento `DEMO-REPROVADO` tem leituras 10,060 e 10,080 mm, erro +0,070 mm. Esses valores servem para teste; não foram extraídos de uma calibração industrial.

## 7. Limitações e conclusão

Os arquivos operacionais disponibilizados usam abas e campos de relatório que não correspondem diretamente ao modelo consolidado. Há divergências de identificação do padrão e do instrumento apontadas no diagnóstico da AV1; o MVP, portanto, não importa esses arquivos automaticamente nem escolhe um padrão de calibração por inferência. A conversão exige confirmação da Schulz sobre pareamento das leituras, tolerâncias, incerteza, rastreabilidade e conteúdo oficial do certificado.

A entrega demonstra o fluxo integrado de entrada estruturada até resultado persistido e PDF demonstrativo, preservando a prevenção de duplicidade e a revisão de conflitos. A adoção operacional depende da validação metrológica, homologação documental e build e teste do executável no ambiente Windows de destino.

## 8. Arquivos do pacote

`07_gerador_certificado.py` · `04_classes.py` · `03_banco.sql` · `Entrada_Modelo.xlsx` · `Resultados_MVP/` · `test_av4.py` · `build.ps1` · `README.md` · este manual em Markdown e PDF. Os códigos de domínio e banco foram trazidos da AV3 para manter o pacote de execução completo.
