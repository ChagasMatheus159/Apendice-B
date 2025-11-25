################################################################################
#   TCC – SCRIPT MESTRE FINAL (VERSão Consolidada)
#   Autor: Matheus Aquino Chagas
#   Objetivo: Processamento, descritiva, regressões e robustez para a monografia
################################################################################


# ==============================================================================
# 1. CONFIGURAÇÃO INICIAL
# ==============================================================================

options(scipen = 999)  # Evita notação científica desnecessária

pacotes <- c(
  "readxl", "dplyr", "fixest", "zoo", "janitor", "modelsummary",
  "ggplot2", "scales", "plm", "car", "flextable"
)

new <- pacotes[!(pacotes %in% installed.packages()[, "Package"])]
if(length(new)) install.packages(new)

invisible(lapply(pacotes, library, character.only = TRUE))



# ==============================================================================
# 2. LEITURA DA BASE E DEFINIÇÃO DA AMOSTRA
# ==============================================================================

file_path  <- "C:/Users/Matheus/Downloads/Base_TCC.xlsx"
sheet_name <- "PAINEL_FINAL_R"

raw_data <- read_excel(file_path, sheet = sheet_name)

lista_selecionada <- c(
  "BRA", "RUS", "IND", "ZAF",
  "MEX", "ARG", "COL", "CHL", "ECU",
  "THA", "MYS", "PHL", "PAK", "BGD",
  "TUR", "UKR", "KAZ", "IRN", "MAR"
)



# ==============================================================================
# 3. TRATAMENTO DE DADOS E CONSTRUÇÃO DAS VARIÁVEIS
# ==============================================================================

df_reg <- raw_data %>%
  clean_names() %>%
  filter(iso_code %in% lista_selecionada) %>%
  rename(
    iso       = iso_code,
    date      = week_date,
    Y         = d_ln_cases_y,
    Str_Raw   = stringency_week,
    ESI_Raw   = esi_week,
    Vacc_Raw  = vacc_week,
    Tests_Raw = tests_week
  ) %>%
  mutate(date = as.Date(date)) %>%
  filter(date <= as.Date("2021-12-20")) %>%
  arrange(iso, date) %>%
  group_by(iso) %>%
  
  mutate(
    
    # Políticas OxCGRT – LOCF
    Str_Temp  = na.locf(Str_Raw, na.rm = FALSE),
    Str_Clean = na.locf(Str_Temp, na.rm = FALSE, fromLast = TRUE),
    
    ESI_Temp  = na.locf(ESI_Raw, na.rm = FALSE),
    ESI_Clean = na.locf(ESI_Temp, na.rm = FALSE, fromLast = TRUE),
    
    Vacc_Temp  = na.locf(Vacc_Raw, na.rm = FALSE),
    Vacc_Clean = na.locf(Vacc_Temp, na.rm = FALSE, fromLast = TRUE),
    
    Str_Clean = coalesce(Str_Clean, 0),
    ESI_Clean = coalesce(ESI_Clean, 0),
    Vacc_Clean = coalesce(Vacc_Clean, 0),
    
    # Testagem – interpolação linear + LOCF
    Tests_Filled = na.approx(Tests_Raw, rule = 2, na.rm = FALSE),
    Tests_Filled = ifelse(
      is.na(Tests_Filled),
      na.locf(na.locf(Tests_Raw, na.rm = FALSE), na.rm = FALSE, fromLast = TRUE),
      Tests_Filled
    ),
    ln_tests = log(coalesce(Tests_Filled, 0) + 1),
    
    # Diferenças semanais (robustez)
    Delta_Str = Str_Clean - lag(Str_Clean, 1),
    Delta_ESI = ESI_Clean - lag(ESI_Clean, 1),
    
    # Defasagens t−2 (transmissão)
    Str_Lag2   = lag(Str_Clean, 2),
    ESI_Lag2   = lag(ESI_Clean, 2),
    Vacc_Lag2  = lag(Vacc_Clean, 2),
    Inter_Lag2 = Str_Lag2 * ESI_Lag2,
    
    # Diferenças defasadas t−2 (robustez)
    D_Str_Lag2   = lag(Delta_Str, 2),
    D_ESI_Lag2   = lag(Delta_ESI, 2),
    D_Inter_Lag2 = D_Str_Lag2 * D_ESI_Lag2,
    
    # Defasagens t−1 (função de reação)
    Y_Lag1    = lag(Y, 1),
    Str_Lag1  = lag(Str_Clean, 1),
    ESI_Lag1  = lag(ESI_Clean, 1),
    Vacc_Lag1 = lag(Vacc_Clean, 1),
    Inter_Lag1 = Str_Lag1 * ESI_Lag1,
    
    # Controles auxiliares
    ln_cases_nivel = log(new_cases_week + 1),
    time_trend     = row_number(),
    
    # Checagem de consistência do Y
    Y_check = log(new_cases_week + 1) - lag(log(new_cases_week + 1)),
    diff_abs = abs(Y_check - Y)
  ) %>%
  ungroup() %>%
  filter(!is.na(Y), !is.na(Str_Lag2))



# ==============================================================================
# 4. DIAGNÓSTICOS – CORRELAÇÃO, VIF, TESTES DE PAINEL
# ==============================================================================

dados_diag <- df_reg %>%
  select(
    "Stringency (t-2)" = Str_Lag2,
    "ESI (t-2)"        = ESI_Lag2,
    "Interação"        = Inter_Lag2,
    "Vacinação (t-2)"  = Vacc_Lag2,
    "Log(Testes)"      = ln_tests
  ) %>%
  na.omit()

datasummary_correlation(
  dados_diag,
  output = "Ap_B1_Correlacao.docx",
  title  = "Matriz de Correlação"
)

modelo_vif <- lm(Y ~ Str_Lag2 + ESI_Lag2 + Inter_Lag2 + Vacc_Lag2 + ln_tests,
                 data = df_reg)

vif_values <- data.frame(
  Variável = names(car::vif(modelo_vif)),
  VIF      = as.numeric(car::vif(modelo_vif))
)

save_as_docx(
  flextable(vif_values) %>% set_caption("Tabela B.2 – VIF"),
  path = "Ap_B2_VIF.docx"
)

pdata <- pdata.frame(df_reg, index = c("iso", "date"))



# ==============================================================================
# 5. ESTATÍSTICAS DESCRITIVAS E FIGURAS
# ==============================================================================

tabela_descritiva <- df_reg %>%
  select(
    "Novos Casos (Semanal)"    = new_cases_week,
    "Stringency Index"         = Str_Raw,
    "Suporte Econômico (ESI)"  = ESI_Raw,
    "Vacinação (%)"            = Vacc_Raw,
    "Novos Testes (por mil)"   = Tests_Raw
  )

datasummary_skim(
  tabela_descritiva,
  output = "Tabela_Descritiva.docx",
  title  = "Estatísticas Descritivas (19 Países)"
)

grafico_dados <- df_reg %>%
  group_by(date) %>%
  summarise(
    Str_Mean   = mean(Str_Raw, na.rm = TRUE),
    ESI_Mean   = mean(ESI_Raw, na.rm = TRUE),
    Vacc_Mean  = mean(Vacc_Raw, na.rm = TRUE),
    Cases_Total = sum(new_cases_week, na.rm = TRUE)
  )

# Gráfico 1 – Políticas
g1 <- ggplot(grafico_dados, aes(x = date)) +
  geom_line(aes(y = Str_Mean, color = "Rigor"), size = 1.2) +
  geom_line(aes(y = ESI_Mean, color = "Suporte"), size = 1.2) +
  labs(title = "Políticas Médias (19 Países)", y = "Índice (0–100)") +
  theme_minimal()

ggsave("Grafico_Politicas.png", g1, width = 8, height = 5)

# Gráfico 2 – Casos
g2 <- ggplot(grafico_dados, aes(x = date, y = Cases_Total)) +
  geom_area(alpha = 0.5) +
  geom_line() +
  labs(title = "Evolução dos Casos Totais (19 Países)", y = "Casos") +
  theme_minimal() +
  scale_y_continuous(labels = label_number(scale_cut = cut_short_scale()))

ggsave("Grafico_Casos.png", g2, width = 8, height = 5)



# ==============================================================================
# 6. REGRESSÕES PRINCIPAIS
# ==============================================================================

m_base <- feols(
  Y ~ Str_Lag2 + ESI_Lag2 + Inter_Lag2 + Vacc_Lag2 | iso + date,
  data = df_reg, vcov = "DK"
)

m_control <- feols(
  Y ~ Str_Lag2 + ESI_Lag2 + Inter_Lag2 + Vacc_Lag2 + ln_tests | iso + date,
  data = df_reg, vcov = "DK"
)

m_reaction <- feols(
  Str_Clean ~ Y_Lag1 + ESI_Lag1 + Vacc_Lag1 | iso + date,
  data = df_reg, vcov = "DK"
)

dict_labels <- c(
  Str_Lag2 = "Stringency (t-2)",
  ESI_Lag2 = "ESI (t-2)",
  Inter_Lag2 = "Interação S×E (t-2)",
  Vacc_Lag2 = "Vacinação (t-2)",
  ln_tests = "Log(Testes)",
  Y_Lag1 = "Cresc. Casos (t-1)",
  ESI_Lag1 = "ESI (t-1)",
  Vacc_Lag1 = "Vacinação (t-1)"
)

modelsummary(
  list("Base" = m_base, "Principal" = m_control),
  coef_map = dict_labels,
  output = "Tabela_1_Transmissao.docx"
)

modelsummary(
  list("Função de Reação" = m_reaction),
  coef_map = dict_labels,
  output = "Tabela_2_Reacao.docx"
)



# ==============================================================================
# 7. EFEITOS MARGINAIS (INTERAÇÃO S×E)
# ==============================================================================

vc  <- vcov(m_control)
cf  <- coef(m_control)

if(all(c("Str_Lag2", "Inter_Lag2") %in% names(cf))){
  
  beta_str <- cf["Str_Lag2"]
  beta_int <- cf["Inter_Lag2"]
  
  vc_sub <- vc[c("Str_Lag2","Inter_Lag2"), c("Str_Lag2","Inter_Lag2")]
  
  ESI_grid <- quantile(df_reg$ESI_Lag2, c(.25, .5, .75), na.rm = TRUE)
  
  resultados <- lapply(ESI_grid, function(esi){
    
    me <- beta_str + beta_int * esi
    grad <- c(1, esi)
    se <- sqrt(t(grad) %*% vc_sub %*% grad)
    ci_low <- me - 1.96*se
    ci_high <- me + 1.96*se
    
    c(ESI = esi, ME = me, SE = se, CI_low = ci_low, CI_high = ci_high)
  })
  
  tabela_me <- as.data.frame(do.call(rbind, resultados))
  
  save_as_docx(
    flextable(tabela_me),
    path = "Ap_D1_Efeitos_Marginais_Stringency.docx"
  )
}



# ==============================================================================
# 8. ROBUSTEZ
# ==============================================================================

m_trend <- feols(
  Y ~ Str_Lag2 + ESI_Lag2 + Inter_Lag2 + Vacc_Lag2 + ln_tests |
    iso + date + iso[time_trend],
  data = df_reg, vcov = "DK"
)

modelsummary(
  list("Original" = m_control, "Com Tendência" = m_trend),
  coef_map = dict_labels,
  output = "Tabela_Robustez_Trend.docx"
)

m_diff <- feols(
  Y ~ D_Str_Lag2 + D_ESI_Lag2 + D_Inter_Lag2 + Vacc_Lag2 + ln_tests |
    iso + date,
  data = df_reg, vcov = "DK"
)

modelsummary(
  list("Nível" = m_control, "Diferença" = m_diff),
  coef_map = dict_labels,
  output = "Tabela_Robustez_Diff.docx"
)

m_nointer <- feols(
  Y ~ Str_Lag2 + ESI_Lag2 + Vacc_Lag2 + ln_tests | iso + date,
  data = df_reg, vcov = "DK"
)

modelsummary(
  list("Com Interação" = m_control, "Sem Interação" = m_nointer),
  coef_map = dict_labels,
  output = "Tabela_Robustez_Interacao.docx"
)

m_lag1 <- feols(
  Y ~ Str_Lag1 + ESI_Lag1 + Inter_Lag1 + Vacc_Lag1 + ln_tests | iso + date,
  data = df_reg, vcov = "DK"
)

modelsummary(
  list("Lag 2 semanas" = m_control, "Lag 1 semana" = m_lag1),
  coef_map = dict_labels,
  output = "Tabela_Robustez_Lag.docx"
)



# ==============================================================================
cat("SCRIPT FINAL CONCLUÍDO! Arquivos gerados com sucesso.\n")
# ==============================================================================

