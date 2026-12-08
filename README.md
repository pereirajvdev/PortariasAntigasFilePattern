# Portarias antigas: nomeações

O processador lê PDFs e documentos Word binários `.doc`. Em PDFs, prioriza a camada textual e usa PyMuPDF para renderizar páginas sem texto suficiente; o Tesseract local, com idioma português, só entra como alternativa para essas páginas. Em `.doc`, extrai o texto do fluxo WordDocument diretamente, sem conversão e sem OCR.

## Instalação e execução

```powershell
python -m pip install -r requirements.txt
```

A simulação é o padrão:

```powershell
python src/main.py "C:\caminho\para\documentos" --limite 10
```

Para renomear:

```powershell
python src/main.py "C:\caminho\para\documentos" --renomear
```

Os resultados são impressos em JSON Lines e registrados em `portarias_nomeacao_resultados.jsonl`; `--relatorio` define outro caminho. A extensão original é preservada.

## Identificação e nomenclatura

O código reaproveita as convenções do PortariaSarh para nomes próprios, setores e nomes completos já padronizados. Para nomes incompletos ou em formatos antigos, analisa o conteúdo. Se o número ou ano do conteúdo divergir do nome original, o conteúdo prevalece e a divergência é registrada no relatório.

Para nomeações de 2009, a classificação exige evidências combinadas: número/ano, verbo de nomeação, pessoa, cargo e setor. O formato é `Portaria nº NNN-2009 - Nomeação - Nome completo - SETOR.doc` ou `.pdf`. O nome usa iniciais maiúsculas e partículas como “da” e “de” em minúsculas; o setor fica em maiúsculas. O mapeamento inclui siglas históricas `SEMA` e `SIC`.

Se o destino já existir e tiver texto idêntico ao `.doc` analisado, o programa preserva as duas cópias com um sufixo numérico, sem sobrescrever. Se o conteúdo for diferente, deixa o caso para revisão manual. Período e contrato podem ser mantidos quando já aparecem em um nome padronizado; não são inferidos para estas portarias.

## Lote de 30/11/2026

Foram processados 259 `.doc` diretamente, sem OCR. Os três números divergentes foram substituídos pelos dados do conteúdo; um deles era uma cópia textual de um destino já existente e recebeu o sufixo `(1)`. A conferência pelo `AuxiliarFilePattern` encontrou 259 nomes no padrão, sem colisões, e reconheceu todos os setores após adicionar `SEMA` e `SIC` à lista auxiliar.

O resultado da aplicação está em `portarias_conteudo_priorizado_2009.jsonl`; a lista de nomes gerada pelo auxiliar está em `C:\Users\Joao Castro\Documents\AuxiliarFilePattern\output\arquivos.txt`. A amostra inicial permanece em `portarias_amostra_2009.jsonl` e `portarias_amostra_texto.txt`.
