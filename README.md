# Gerador de Relatório Quizizz/Wayground com Dicionário de Habilidades

Este script gera relatórios diagnósticos em **HTML responsivo** e **PDF A4** a partir de:

1. Exportação do Quizizz/Wayground (`.xlsx`);
2. Planilha do quiz com aba **Mapa Diagnóstico**;
3. Opcionalmente, o **Dicionário de Habilidades**.

## Instalação

```powershell
pip install pandas openpyxl reportlab
```

## Comando recomendado no PowerShell

```powershell
python gerar_relatorio_quizizz.py `
  --resultado "entrada/2º bimestre/Matematica 7 ano - Resultado.xlsx" `
  --mapa "entrada/2º bimestre/Matematica 7 ano - Quiz.xlsx" `
  --dicionario "entrada/dicionario_habilidades_organizadores_curriculares.xlsx" `
  --componente "Matemática" `
  --turma "7º ano" `
  --bimestre "2º Bimestre" `
  --professor "Paulo Mallan" `
  --escola "Escola Estadual Padre José Daniel" `
  --saida-html "saida/relatorio_matematica_7ano_2bimestre.html" `
  --saida-pdf "saida/relatorio_matematica_7ano_2bimestre.pdf"
```

> No PowerShell, o caractere de quebra de linha é a crase/backtick: `` ` ``. Ele precisa ser o último caractere da linha, sem espaço depois.

## O que muda com o dicionário?

Quando você informa `--dicionario`, o relatório passa a trazer a seção **Leitura pedagógica por habilidade**, incluindo:

- título pedagógico da habilidade;
- o que se espera do estudante;
- desempenho da turma;
- questões que avaliaram a habilidade;
- dificuldades comuns;
- encaminhamento sugerido;
- sugestão de atividade;
- fonte/página do organizador curricular, quando disponível.

## Estrutura esperada do dicionário

A aba deve se chamar preferencialmente **Dicionário** e conter ao menos a coluna:

- `Código`

Colunas recomendadas:

- `Título pedagógico`
- `Objeto de conhecimento`
- `Descrição da habilidade`
- `Expectativa de aprendizagem`
- `O que se espera do estudante`
- `Evidências de aprendizagem`
- `Dificuldades comuns`
- `Encaminhamento sugerido`
- `Sugestão de atividade`
- `Sugestão de material didático`
- `Arquivo`
- `Página(s)`

## Sem dicionário

O script continua funcionando sem `--dicionario`, mas a análise pedagógica fica mais genérica.
