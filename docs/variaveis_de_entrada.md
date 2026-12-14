# Variáveis de entrada

A chave de ligação entre as planilhas é `id_finep`, e cada linha corresponde a um participante em um momento (`momento` = `pre` ou `pos`). As planilhas não acompanham este repositório.

## FINEP_Base_ITT_Cobb.xlsx

| Aba | Colunas usadas | Uso |
|---|---|---|
| `tapete_sessoes` (baropodometria) | `velocidade_m_s`; `tempo_de_apoio_duplo_ms_all` (DS); `tempo_de_apoio_simples_ms_all` (SS) | Marcha: velocidade (0 = ausente); apoio duplo % = DS/(DS+SS)×100; apoio simples % = SS/[2×(DS+SS)]×100 |
| `cybex_tronco_time` | `CON_60_Flex_PeakTorque_Value`; `CON_60_Ext_PeakTorque_Value` | Tronco, concêntrico a 60°/s: flexor, extensor e razão flexor ÷ extensor |
| `cybex_ombro_time` | `CON_60_IR_PeakTorque_R_Value`, `_L_Value`; `CON_60_ER_PeakTorque_R_Value`, `_L_Value` | Ombro, concêntrico a 60°/s: rotadores internos e externos (média D/E) e razão RE ÷ RI |
| `largo_ITT` | `grupo`; `sexo`; `red_idade_calc_pre`; `red_imc_pre` | Grupo da chave mestre e descrição da amostra |
| `cobb` | `cobb_pre` | Descrição da amostra |

A coluna `Ratio` da Cybex não é usada, porque está em percentual: as razões são calculadas a partir dos torques.

## Acelerometria_ActiGraph_pre_pos.xlsx

Abas `pre_intervencao` e `pos_intervencao` (ActiGraph GT3X, épocas de 60 s, pontos de corte de Freedson, 1998).

| Coluna | Uso |
|---|---|
| `criterio_4dias_10h` | Validade do registro no momento (`sim` = pelo menos 4 dias com 10 h ou mais de uso) |
| `passos_total`, `dias_registrados` | Passos por dia = passos_total ÷ dias_registrados |
| `sedentario_total_pct` | Tempo sedentário (% do tempo de uso) |
| `afmv_total_min` | AFMV no período de monitoramento (min); na sensibilidade, ÷ dias_registrados |

## Os 12 parâmetros do escore

| Domínio | Parâmetro | Sentido no escore |
|---|---|---|
| Marcha | Velocidade (m/s) | z |
| Marcha | Apoio duplo (%) | −z |
| Marcha | Apoio simples (%) | z |
| Tronco | Torque flexor (N·m) | z |
| Tronco | Torque extensor (N·m) | z |
| Tronco | Razão flexor/extensor | −\|z\| |
| Ombro | Torque dos rotadores internos (N·m) | z |
| Ombro | Torque dos rotadores externos (N·m) | z |
| Ombro | Razão RE/RI | −\|z\| |
| Atividade física | Passos por dia | z |
| Atividade física | Tempo sedentário (%) | −z |
| Atividade física | AFMV no período (min) | z |

Como apoio simples = 50 − apoio duplo/2, os dois parâmetros produzem o mesmo teste.
