# AUDITOR 5x2 — versão 0.3.2

Aplicativo Streamlit para auditar escalas 5x2 em dois modelos de funcionamento dominical.

## Modelos de loja

1. **Modelo padrão — domingo de 6 horas**: domingo trabalhado = 6h; compensação de referência = 4 × 08:48, ou 3 × 08:48 quando há feriado/fechamento e a folga fixa não coincide com o fechamento.
2. **Modelo especial — domingo normal de 8h24**: domingo trabalhado = 08:24; compensação de referência = 4 × 08:24, ou 3 × 08:24 quando há feriado/fechamento e a folga fixa não coincide com o fechamento. Exige folga antecipada explícita como `FOLGA`, diferente da folga fixa amarela.

## Regras novas da versão 0.3.2

- Folga variável vinculada ao domingo não pode ser marcada em feriado ou dia de loja fechada. `FECHADO` não substitui `FOLGA`.
- No modelo padrão, se o colaborador trabalhar no domingo, o motor verifica a existência de uma folga variável explícita em dia aberto na semana anterior.
- Colaboradores sinalizados como `FÉRIAS` ou `AFASTADO` recebem apontamento `ATENÇÃO`; as datas sinalizadas são excluídas das verificações normais de jornada, folgas, domingos e sequência de trabalho.
- Se férias/afastamento ocupar apenas parte do período, os demais dias continuam sendo auditados. Se o status estiver indicado em coluna de identificação/função fora das colunas de data, o colaborador inteiro é colocado em atenção e excluído das verificações normais.
- Férias e afastamentos não são contabilizados como folgas comuns.

## Regras gerais

- Limite semanal configurável: 42h por padrão.
- Jornada normal: 08:24; compensada: 08:48 (conforme modelo).
- Máximo de 5 dias consecutivos no 5x2; transição inicial 6x1 com limite específico configurável.
- Folga fixa identificada por preenchimento amarelo.
- Dias fechados reconhecidos pelo texto `FECHADO` no cabeçalho; padronização obrigatória para todas as lojas.
- Reconhecimento dinâmico de cabeçalhos, datas, linhas, colunas, setores e quantidade variável de colaboradores.
- Auditoria somente até a última data efetivamente preenchida; semanas incompletas não recebem conclusão definitiva de limite semanal/compensação.
- A planilha original é preservada; o aplicativo cria `AUDITORIA - CORRECOES` e relatório PDF.
- Nenhum horário ou folga é alterado automaticamente.

## Instalação

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Publicação no Streamlit Community Cloud

Enviar `app.py`, `engine.py`, `requirements.txt` e `README.md` para a raiz do repositório GitHub (branch `main`). Aguardar o redeploy. Não enviar `__pycache__`.

## Atenção

A ferramenta apoia a conferência operacional. Regras legais, contratuais e coletivas devem ser validadas pelo responsável competente. Situações de `ATENÇÃO` exigem análise humana.
