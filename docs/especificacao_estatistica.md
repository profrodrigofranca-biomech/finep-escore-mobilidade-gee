# Especificação estatística

## Amostra

- Unidade de análise: observação (`id_finep` × momento).
- Uma observação é incluída quando, naquele momento, a acelerometria é válida (`criterio_4dias_10h`) e os 12 parâmetros estão completos. Os dois momentos não são exigidos.
- O grupo é o da chave mestre (`largo_ITT.grupo`). Os participantes com alocação ainda em conferência (id_finep 7, 22, 98, 106, 110, 115 e 143) são analisados no grupo da chave mestre.

## Construção do escore

1. z = (valor − média de referência) / DP de referência, com ddof = 1. A referência é o pré dos participantes incluídos, aplicada também ao pós. Cada momento nunca é padronizado pela própria média, porque isso apagaria a mudança.
2. −z em apoio duplo e em tempo sedentário. −|z| nas duas razões, tratadas como índices de equilíbrio.
3. Subescore = média dos 3 z do domínio. EMF_z = média dos 4 subescores. EMF_100 = 50 + 10 × EMF_z, limitado entre 0 e 100.

## Modelos GEE

Todos os modelos usam a mesma especificação, implementada com `statsmodels.formula.api.gee`:

- dados em formato longo, `groups = id_finep`;
- família gaussiana com ligação identidade;
- correlação de trabalho exchangeable. Com clusters de tamanho 1 e 2, o estimador de momentos pode passar de 1; nesse caso a correlação é fixada em 0,99 (classe `ExchangeableLimitada`) e o desfecho é sinalizado;
- erro-padrão robusto sanduíche com correção para amostras pequenas de Mancl e DeRouen (`cov_type="bias_reduced"`);
- tempo com PRE como referência e grupo com CON como referência;
- IC 95% e p pela aproximação normal; testes de Wald pela distribuição qui-quadrado.

Desfechos (17): EMF_100 (primário), os subescores de marcha, tronco, ombro e atividade física (em z) e os 12 parâmetros (na unidade original).

1. **Efeito do tempo**, `y ~ C(tempo)`: médias estimadas no pré e no pós, variação pós − pré (IC 95%, p) e variação ÷ DP do pré.
2. **Efeito da intervenção**, `y ~ C(grupo) * C(tempo)`:
   - médias por grupo e momento;
   - variação pós − pré em cada grupo (contraste linear);
   - Wald da interação grupo × tempo (3 gl);
   - Wald do efeito de grupo no pré (3 gl).
3. **Comparação entre dispositivos**, no mesmo modelo: diferença da variação pós − pré entre os 6 pares (MERCUR×BORT, MERCUR×PLACEBO, BORT×PLACEBO, MERCUR×CON, BORT×CON, PLACEBO×CON), com p de Holm para os 6 pares. Os pares são comparados também nas médias do pós e do pré.
4. **Holm**: o EMF_100 não é corrigido. Formam famílias os 4 subescores e os 12 parâmetros (efeito do tempo e interação), além das 6 comparações entre pares de cada desfecho.
5. **Sensibilidade do EMF_100**:
   - (a) correlação independence;
   - (b) sanduíche sem a correção de Mancl e DeRouen;
   - (c) AFMV em min/dia.

## Pressuposto

As estimativas do GEE são consistentes sob perdas completamente aleatórias (MCAR). A mudança individual vem dos participantes com os dois momentos; os demais contribuem com uma única medida.

## Referências

- LIANG, K.-Y.; ZEGER, S. L. Longitudinal data analysis using generalized linear models. **Biometrika**, v. 73, n. 1, p. 13-22, 1986.
- ZEGER, S. L.; LIANG, K.-Y. Longitudinal data analysis for discrete and continuous outcomes. **Biometrics**, v. 42, n. 1, p. 121-130, 1986.
- MANCL, L. A.; DEROUEN, T. A. A covariance estimator for GEE with improved small-sample properties. **Biometrics**, v. 57, n. 1, p. 126-134, 2001.
- HOLM, S. A simple sequentially rejective multiple test procedure. **Scandinavian Journal of Statistics**, v. 6, n. 2, p. 65-70, 1979.
- SEABOLD, S.; PERKTOLD, J. Statsmodels: econometric and statistical modeling with Python. In: PYTHON IN SCIENCE CONFERENCE, 9., 2010, Austin. **Proceedings** [...]. Austin: SciPy, 2010. p. 92-96.
