# Escore de Mobilidade Funcional no ensaio FINEP: análise por GEE

Código da análise estatística do Escore de Mobilidade Funcional (EMF) antes e depois de 16 semanas de intervenção no ensaio clínico randomizado FINEP ([NCT06970470](https://clinicaltrials.gov/study/NCT06970470)). O ensaio testa órteses posturais em idosos com hipercifose torácica, com quatro grupos:

| Grupo | Descrição |
|---|---|
| CON | controle, sem órtese |
| PLACEBO | órtese placebo |
| MERCUR | órtese postural brasileira |
| BORT | órtese postural alemã |

A análise inferencial usa **somente equações de estimação generalizadas (GEE)**.

O escore segue França et al. (2027): 12 parâmetros em quatro domínios (marcha, tronco, ombro e atividade física), padronizados em escore z e combinados com pesos iguais.

> FRANÇA, R. A.; PRINTES, C. B.; BRAUNER, F. de O.; MAISONNAVE, I. G. W.; BAPTISTA, R. R. Development and characterization of a composite functional mobility score in hyperkyphotic older adults: integrating gait, isokinetic trunk and shoulder strength, and physical activity level. **Journal of Bodywork and Movement Therapies**, v. 49, p. 82-86, jun. 2027. DOI: https://doi.org/10.1016/j.jbmt.2026.11.035.

## Conteúdo

| Arquivo | Função |
|---|---|
| `analise_gee_escore_mobilidade.py` | Monta a amostra, calcula o escore, ajusta os modelos GEE e grava a planilha de resultados e as figuras |
| `gerar_documentos_abnt.py` | Gera os relatórios de resultados e de métodos em Word (ABNT) a partir dos resultados |
| `requirements.txt` | Versões exatas das bibliotecas usadas |
| `docs/variaveis_de_entrada.md` | Planilhas, abas e colunas lidas pelo código |
| `docs/especificacao_estatistica.md` | Especificação completa do escore e dos modelos |

**Os dados individuais dos participantes não estão neste repositório.** Figuras, tabelas e resultados também ficam de fora, porque constam na publicação.

## Como reproduzir

Requer Python 3.14. Para gerar os documentos Word, o Word não é necessário: eles são criados com `python-docx`.

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows  (Linux/macOS: source .venv/bin/activate)
pip install -r requirements.txt
```

Coloque as duas planilhas de entrada (`FINEP_Base_ITT_Cobb.xlsx` e `Acelerometria_ActiGraph_pre_pos.xlsx`) na pasta-mãe dos scripts ou indique a pasta pela variável de ambiente `FINEP_BASES`:

```bash
set FINEP_BASES=C:\caminho\para\as\bases      # Windows  (Linux/macOS: export FINEP_BASES=/caminho)
python analise_gee_escore_mobilidade.py
python gerar_documentos_abnt.py
```

As saídas são gravadas em `outputs/`.

O script confere a amostra esperada: 91 participantes e 128 observações. Se os dados forem outros, ajuste ou remova essa checagem. As frases interpretativas de `gerar_documentos_abnt.py` foram redigidas para a rodada de 14/12/2026 e devem ser relidas se os dados mudarem. Os números do texto, por sua vez, vêm sempre dos resultados.

## Resumo da análise

- **Inclusão por momento**: entra a observação (participante × momento) com acelerometria válida (pelo menos 4 dias com 10 h ou mais de uso) e com os 12 parâmetros completos. Os dois momentos não são exigidos.
- **Escore**: z = (x − média do pré) / DP do pré (ddof = 1), usando como referência o pré dos incluídos, aplicada também ao pós.
  - Inverte-se o sinal (−z) em apoio duplo e em tempo sedentário.
  - Usa-se −|z| nas razões flexor/extensor do tronco e RE/RI do ombro.
  - Cada subescore é a média dos 3 z do domínio. EMF_z é a média dos 4 subescores, e EMF_100 = 50 + 10 × EMF_z (limitado entre 0 e 100).
- **GEE** (`statsmodels`, `smf.gee`):
  - família gaussiana com ligação identidade;
  - cluster = participante;
  - correlação de trabalho exchangeable, limitada a 0,99 quando o estimador de momentos ultrapassa 1;
  - erro-padrão sanduíche com correção de Mancl e DeRouen (`cov_type="bias_reduced"`).
- **Modelos** (cada um dos 17 desfechos, isto é, EMF_100, os 4 subescores e os 12 parâmetros, tem seus próprios modelos):
  - `y ~ tempo`: efeito do tempo;
  - `y ~ grupo * tempo`: médias por grupo e momento, variação pós − pré em cada grupo, Wald da interação (3 gl), Wald do grupo no pré e seis comparações entre pares (diferença das diferenças, pós e pré).
- **Holm**: o EMF_100 (primário) não é corrigido. Corrige-se a família dos 4 subescores, a família dos 12 parâmetros e as 6 comparações entre pares.
- **Sensibilidade do EMF_100**:
  - correlação independence;
  - sanduíche sem a correção de Mancl e DeRouen;
  - AFMV em min/dia.

## Como citar

FRANÇA, R. A. **finep-escore-mobilidade-gee**: análise por equações de estimação generalizadas do Escore de Mobilidade Funcional no ensaio clínico FINEP (NCT06970470). [S. l.]: GitHub, 2026. Disponível em: https://github.com/profrodrigofranca-biomech/finep-escore-mobilidade-gee.

Veja também `CITATION.cff`.

## Licença

Código sob a licença MIT (ver `LICENSE`).
