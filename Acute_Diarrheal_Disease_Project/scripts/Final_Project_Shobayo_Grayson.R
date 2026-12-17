# =============================================================================
# HLTH 650 - Methods in Field Epidemiology
# Final Project: Epidemiological Investigation of an Increase in Acute
# Diarrheal Disease Across Five Communities
# Authors: Ifeoluwanimi Praise Shobayo and Kali Grayson
# Date: December 16, 2026
#
# HOW TO RUN
#   Folder layout (as required by the project instructions):
#     Acute_Diarrheal_Disease_Project/
#       data/     - original Excel dataset (not modified by this script)
#       scripts/  - this script
#       outputs/  - tables (CSV) and figures (PNG) written by this script
#       reports/  - technical report and executive briefing
#   Open the project folder (or this script) in RStudio and click "Source",
#   or run from a terminal:  Rscript scripts/Final_Project_Shobayo_Grayson.R
#   The script finds the project folder and the Excel file automatically,
#   so no file paths need to be edited.
#
#   Packages used: readxl, dplyr, tidyr, ggplot2, lubridate, epiR, broom.
#   Install once if missing:
#   install.packages(c("readxl","dplyr","tidyr","ggplot2","lubridate",
#                      "epiR","broom"))
# =============================================================================

suppressPackageStartupMessages({
  library(readxl)     # import Excel workbook
  library(dplyr)      # data management
  library(tidyr)      # reshaping tables
  library(ggplot2)    # figures
  library(lubridate)  # dates
  library(epiR)       # 2x2 epidemiological measures
  library(broom)      # tidy model output (odds ratios and CIs)
})

if (!interactive()) pdf(NULL)  # batch runs: do not write a stray Rplots.pdf

# ---- 0. Locate project folder, data file and output folder --------------------
# Works when sourced in RStudio, run with Rscript, or run from the project root.
script_dir <- tryCatch({
  args <- commandArgs(trailingOnly = FALSE)
  f <- sub("^--file=", "", args[grep("^--file=", args)])
  if (length(f) == 1) dirname(normalizePath(f))
  else if (!is.null(sys.frames()[[1]]$ofile)) dirname(normalizePath(sys.frames()[[1]]$ofile))
  else getwd()
}, error = function(e) getwd())
root_candidates <- unique(c(getwd(), dirname(getwd()), script_dir, dirname(script_dir)))
project_root <- root_candidates[dir.exists(file.path(root_candidates, "data"))][1]
if (is.na(project_root)) stop("Cannot find the 'data' folder. Open the project folder in RStudio.")

data_files <- list.files(file.path(project_root, "data"), pattern = "\\.xlsx$",
                         full.names = TRUE)
data_files <- data_files[!grepl("^~\\$", basename(data_files))]  # skip Excel lock files
if (length(data_files) == 0) stop("Place the original Excel dataset in the data/ folder.")
data_path <- data_files[1]
cat("Using dataset:", data_path, "\n")

out_tab <- file.path(project_root, "outputs", "tables")
out_fig <- file.path(project_root, "outputs", "figures")
dir.create(out_tab, recursive = TRUE, showWarnings = FALSE)
dir.create(out_fig, recursive = TRUE, showWarnings = FALSE)

# Helper functions: save a table as CSV and a figure as PNG; format n (%)
save_table <- function(x, name) {
  print(x, n = Inf)
  write.csv(x, file.path(out_tab, name), row.names = FALSE, na = "")
  invisible(x)
}
save_fig <- function(p, name, width = 7.5, height = 4.2) {
  print(p)
  ggsave(file.path(out_fig, name), p, width = width, height = height, dpi = 300, bg = "white")
}
n_pct <- function(n, d) sprintf("%d (%.2f%%)", n, 100 * n / d)

# =============================================================================
# TASK 1 - DATA IMPORTATION, MANAGEMENT AND CLEANING
# =============================================================================
excel_sheets(data_path)                                  # Line List, Codebook, Teaching Guide
raw <- read_excel(data_path, sheet = "Line List")        # original data; never overwritten
codebook <- read_excel(data_path, sheet = "Codebook")

# 1.2 Dimensions and structure
dim(raw)                                                 # expected 150 rows x 18 columns
glimpse(raw)

# 1.3 Variable types and measurement levels
measurement_level <- c(
  Person_ID = "Nominal (identifier)", Community = "Nominal", Age_Years = "Ratio",
  Sex = "Nominal", Disease_Status = "Nominal (binary outcome)",
  Interview_Date = "Interval (calendar date)", Symptom_Onset_Date = "Interval (calendar date)",
  Exposure_Reference_Date = "Interval (calendar date)", Drinking_Water_Source = "Nominal",
  Water_Treatment = "Nominal (binary)", Sanitation_Type = "Nominal",
  Handwashing_Before_Eating = "Ordinal", Handwashing_After_Toilet = "Ordinal",
  Ate_Raw_Vegetables_7_Days = "Nominal (binary)", Ate_Street_Vended_Food_7_Days = "Nominal (binary)",
  Ate_Food_From_Common_Event_7_Days = "Nominal (binary)", Hospitalized = "Nominal",
  Illness_Outcome = "Nominal")
variable_types <- tibble(Variable = names(raw),
                         R_class = sapply(raw, function(x) class(x)[1]),
                         Measurement_level = unname(measurement_level[names(raw)]))
save_table(variable_types, "Task1_Variable_Types.csv")

# 1.4 Missing observations
missing <- tibble(Variable = names(raw), Missing = colSums(is.na(raw)),
                  Percent = round(100 * Missing / nrow(raw), 2))
save_table(missing, "Task1_Missing_Values.csv")
# The only missing values are onset dates; check they all belong to non-cases
table(raw$Disease_Status, Onset_missing = is.na(raw$Symptom_Onset_Date))

# 1.5-1.6 Duplicate records and unique identifiers
cat("Duplicate records:", sum(duplicated(raw)), "\n")
cat("Duplicate Person_IDs:", sum(duplicated(raw$Person_ID)), "\n")
stopifnot(nrow(raw) == 150, ncol(raw) == 18, !anyDuplicated(raw),
          !anyNA(raw$Person_ID), !anyDuplicated(raw$Person_ID))

# 1.7 Distribution and consistency of categorical variables
cat_vars <- setdiff(names(raw)[sapply(raw, is.character)], "Person_ID")
for (v in cat_vars) { cat("\n", v, "\n"); print(table(raw[[v]], useNA = "ifany")) }

# 1.8-1.9 Convert categorical variables to factors (with explicit reference
# levels listed first) and date-times to Date. No values are deleted or changed;
# the 94 blank onset dates (all non-cases) and "Not applicable" clinical
# entries are structural, so they are kept rather than imputed or removed.
dd <- raw %>%
  mutate(
    Community = factor(Community),
    Sex = factor(Sex, levels = c("Female", "Male")),
    Disease_Status = factor(Disease_Status, levels = c("Case", "Non-case")),
    Drinking_Water_Source = factor(Drinking_Water_Source,
      levels = c("Borehole", "Piped", "Protected well", "River/stream", "Unprotected well")),
    Water_Treatment = factor(Water_Treatment, levels = c("No", "Yes")),
    Sanitation_Type = factor(Sanitation_Type,
      levels = c("Improved latrine", "Open defecation", "Shared latrine")),
    Handwashing_Before_Eating = factor(Handwashing_Before_Eating, levels = c("Always", "Never", "Sometimes")),
    Handwashing_After_Toilet = factor(Handwashing_After_Toilet, levels = c("Always", "Never", "Sometimes")),
    across(c(Ate_Raw_Vegetables_7_Days, Ate_Street_Vended_Food_7_Days,
             Ate_Food_From_Common_Event_7_Days), ~ factor(.x, levels = c("No", "Yes"))),
    Hospitalized = factor(Hospitalized, levels = c("Yes", "No", "Not applicable")),
    Illness_Outcome = factor(Illness_Outcome),
    across(c(Interview_Date, Symptom_Onset_Date, Exposure_Reference_Date), as_date),
    Case_Status = as.integer(Disease_Status == "Case"),           # 1 = case, 0 = non-case
    Age_Group = cut(Age_Years, breaks = c(0, 18, 40, 60, Inf), right = FALSE,
                    labels = c("0-17", "18-39", "40-59", "60+")))
stopifnot(all(colSums(is.na(dd[names(raw)])) == missing$Missing))  # nothing lost in conversion

# 1.10 Descriptive summary of the cleaned dataset
summary(dd)

# =============================================================================
# TASK 2 - DESCRIPTIVE EPIDEMIOLOGY: PERSON
# =============================================================================
# Age is continuous: mean/SD plus median/IQR (to check skew). Categorical
# variables: frequencies and percentages.
dd %>% count(Disease_Status) %>% mutate(Percent = round(100 * n / sum(n), 2))
dd %>% summarise(Mean = mean(Age_Years), SD = sd(Age_Years), Median = median(Age_Years),
                 Q1 = quantile(Age_Years, .25), Q3 = quantile(Age_Years, .75),
                 Min = min(Age_Years), Max = max(Age_Years))
dd %>% count(Sex) %>% mutate(Percent = round(100 * n / sum(n), 2))

groups <- list(Overall = dd, Cases = filter(dd, Disease_Status == "Case"),
               Non_cases = filter(dd, Disease_Status == "Non-case"))
col_summary <- function(df) c(
  sprintf("%.2f +/- %.2f", mean(df$Age_Years), sd(df$Age_Years)),
  n_pct(as.integer(table(df$Age_Group)), nrow(df)),
  n_pct(as.integer(table(df$Sex)), nrow(df)))
table1 <- tibble(Characteristic = c("Age, mean +/- SD (years)", levels(dd$Age_Group), levels(dd$Sex)),
                 Overall = col_summary(groups$Overall), Cases = col_summary(groups$Cases),
                 Non_cases = col_summary(groups$Non_cases))
save_table(table1, "Table1_Demographic_Characteristics.csv")

# Row percentages = sample case proportion within each age group / sex
status_by <- function(v, label) dd %>%
  count(Category = .data[[v]], Disease_Status) %>%
  pivot_wider(names_from = Disease_Status, values_from = n, values_fill = 0) %>%
  mutate(Characteristic = label, Total = Case + `Non-case`,
         Cases = n_pct(Case, Total), Non_cases = n_pct(`Non-case`, Total)) %>%
  select(Characteristic, Category, Total, Cases, Non_cases)
table2 <- bind_rows(status_by("Age_Group", "Age group"), status_by("Sex", "Sex"))
save_table(table2, "Table2_Disease_Status_by_Age_and_Sex.csv")

# =============================================================================
# TASK 3 - DESCRIPTIVE EPIDEMIOLOGY: PLACE
# =============================================================================
# 30 people were sampled per community and no population denominators exist,
# so these are SAMPLE CASE PROPORTIONS, not attack rates.
table3 <- dd %>% count(Community, Disease_Status) %>%
  pivot_wider(names_from = Disease_Status, values_from = n) %>%
  transmute(Community, Cases = Case, Non_cases = `Non-case`, Total = Case + `Non-case`,
            Sample_case_proportion_pct = round(100 * Case / Total, 2))
save_table(table3, "Table3_Cases_by_Community.csv")

fig1 <- ggplot(table3, aes(Community, Cases)) +
  geom_col(fill = "steelblue", colour = "black", width = 0.8) +
  geom_text(aes(label = Cases), vjust = -0.4, size = 3.8) +
  scale_y_continuous(expand = expansion(mult = c(0, 0.12))) +
  labs(title = "Number of Cases by Community", x = "Community", y = "Number of cases",
       caption = "n = 56 cases among 150 sampled participants (30 per community).") +
  theme_minimal(base_size = 12)
save_fig(fig1, "Figure1_Cases_by_Community.png")

# =============================================================================
# TASK 4 - DESCRIPTIVE EPIDEMIOLOGY: TIME
# =============================================================================
cases <- filter(dd, Disease_Status == "Case")            # restrict to cases
stopifnot(nrow(cases) == 56, !anyNA(cases$Symptom_Onset_Date))
summary(cases$Symptom_Onset_Date)

# Daily counts, keeping days with zero cases so the curve is continuous
table4 <- cases %>% count(Date = Symptom_Onset_Date, name = "Cases") %>%
  complete(Date = seq(min(Date), max(Date), by = "day"), fill = list(Cases = 0))
stopifnot(sum(table4$Cases) == 56)
save_table(table4, "Table4_Daily_Cases.csv")   # imported into Excel for Figure 2
table4 %>% filter(Cases == max(Cases))           # peak date(s)

# R preview of the epidemic curve (the submitted Figure 2 is built in Excel
# from Table4_Daily_Cases.csv: column chart, gap width 0%)
fig2 <- ggplot(table4, aes(Date, Cases)) +
  geom_col(width = 1, fill = "steelblue", colour = "black") +
  scale_x_date(date_breaks = "2 days", date_labels = "%b %d") +
  labs(title = "Epidemic Curve of Acute Diarrheal Disease Cases (R preview)",
       x = "Symptom onset date", y = "Number of cases") +
  theme_minimal(base_size = 12)
save_fig(fig2, "Figure2_Epidemic_Curve_R_preview.png")

# =============================================================================
# TASK 5 - EXPOSURE ASSESSMENT AND BIVARIATE ANALYSIS
# =============================================================================
# For each exposure: contingency table, row percentages, expected counts,
# Pearson chi-square test (Yates correction is R's default for 2x2 tables),
# and crude ORs with 95% profile-likelihood CIs from univariable logistic
# regression. The reference category is the first factor level (set above):
# Borehole, No treatment, Improved latrine, Always, No consumption.
exposures <- c(Drinking_Water_Source = "Drinking-water source",
               Water_Treatment = "Water treatment",
               Sanitation_Type = "Sanitation type",
               Handwashing_Before_Eating = "Handwashing before eating",
               Handwashing_After_Toilet = "Handwashing after toilet use",
               Ate_Raw_Vegetables_7_Days = "Raw vegetables",
               Ate_Street_Vended_Food_7_Days = "Street-vended food",
               Ate_Food_From_Common_Event_7_Days = "Food from common event")
t5 <- list(); t6 <- list(); expected <- list()
for (v in names(exposures)) {
  cat("\n==== ", exposures[[v]], " ====\n")
  tab <- table(dd[[v]], dd$Disease_Status)
  print(addmargins(tab))                                  # 5.1 contingency table
  print(round(100 * prop.table(tab, 1), 2))               # 5.2 row percentages
  test <- chisq.test(tab)                                 # 5.4 Pearson chi-square
  print(round(test$expected, 2))                          # 5.3 expected counts
  stopifnot(min(test$expected) >= 5)                      # assumption met for every table
  print(test)
  expected[[v]] <- tibble(Exposure = exposures[[v]], Category = rownames(tab),
                          Expected_cases = round(test$expected[, "Case"], 2),
                          Expected_non_cases = round(test$expected[, "Non-case"], 2))
  t5[[v]] <- tibble(Exposure = exposures[[v]], Category = rownames(tab),
                    Cases = n_pct(tab[, "Case"], rowSums(tab)),
                    Non_cases = n_pct(tab[, "Non-case"], rowSums(tab)))
  # 5.5 crude OR and 95% CI (exponentiated logistic regression coefficients)
  fit <- glm(reformulate(v, "Case_Status"), data = dd, family = binomial)
  or <- tidy(fit, exponentiate = TRUE, conf.int = TRUE) %>% filter(term != "(Intercept)")
  t6[[v]] <- tibble(Exposure = exposures[[v]],
                    Comparison = paste(levels(dd[[v]])[-1], "vs", levels(dd[[v]])[1]),
                    OR = round(or$estimate, 2), CI_lower = round(or$conf.low, 3),
                    CI_upper = round(or$conf.high, 3),
                    Chi_square = round(unname(test$statistic), 2),
                    df = unname(test$parameter), p_value = signif(test$p.value, 3))
}
save_table(bind_rows(t5), "Table5_Exposure_Distribution.csv")
save_table(bind_rows(t6), "Table6_Crude_Odds_Ratios.csv")
save_table(bind_rows(expected), "Task5_Expected_Cell_Counts.csv")

# epiR check for the binary exposures (Wald CIs; exposed group first in 2x2)
for (v in names(exposures)) {
  if (nlevels(dd[[v]]) != 2) next
  tab2 <- table(relevel(dd[[v]], ref = "Yes"), dd$Disease_Status)
  cat("\n epiR 2x2:", exposures[[v]], "\n"); print(epi.2by2(tab2, method = "case.control"))
}

# Figure 3 - additional figure: sample case proportion by drinking-water source
fig3_data <- dd %>% count(Drinking_Water_Source, Disease_Status) %>%
  pivot_wider(names_from = Disease_Status, values_from = n) %>%
  mutate(Total = Case + `Non-case`, Pct = 100 * Case / Total,
         Label = sprintf("%.1f%% (%d/%d)", Pct, Case, Total),
         Drinking_Water_Source = reorder(Drinking_Water_Source, Pct))
fig3 <- ggplot(fig3_data, aes(Drinking_Water_Source, Pct)) +
  geom_col(fill = "steelblue", colour = "black", width = 0.65) +
  geom_text(aes(label = Label), hjust = -0.08, size = 3.6) +
  coord_flip(ylim = c(0, 112)) + scale_y_continuous(breaks = seq(0, 100, 20)) +
  labs(title = "Sample Case Proportion by Drinking-Water Source",
       x = "Drinking-water source", y = "Sample case proportion (%)",
       caption = "Labels show cases / participants using each source; not attack rates.") +
  theme_minimal(base_size = 12)
save_fig(fig3, "Figure3_Case_Proportion_by_Water_Source.png", 8, 4)

# =============================================================================
# TASK 6 - EXPLORATORY MULTIVARIABLE LOGISTIC REGRESSION
# =============================================================================
# Outcome: Disease_Binary (1 = case, 0 = non-case). Predictors limited to three
# (56 cases): drinking-water source and water treatment (strongest crude
# associations) and age (potential confounder). Reference: piped water (the
# safest source) and no treatment.
dd_model <- dd %>% mutate(Disease_Binary = Case_Status,   # 1 = case, 0 = non-case
                          Drinking_Water_Source = relevel(Drinking_Water_Source, ref = "Piped"))
table(dd_model$Disease_Binary)                           # 94 zeros, 56 ones
model_adj <- glm(Disease_Binary ~ Drinking_Water_Source + Water_Treatment + Age_Years,
                 data = dd_model, family = binomial)
summary(model_adj)
table7 <- tidy(model_adj, exponentiate = TRUE, conf.int = TRUE) %>%
  filter(term != "(Intercept)") %>%
  transmute(Predictor = term, Adjusted_OR = round(estimate, 3),
            CI_lower = round(conf.low, 3), CI_upper = round(conf.high, 3),
            p_value = signif(p.value, 3))
save_table(table7, "Table7_Adjusted_Odds_Ratios.csv")
# Sparse data and stability checks
table(dd_model$Drinking_Water_Source, dd_model$Disease_Status)
glance(model_adj)
c(Cases = sum(dd$Case_Status), Coefficients = length(coef(model_adj)) - 1,
  Iterations = model_adj$iter, Converged = model_adj$converged)

# =============================================================================
# TASK 7 - CLINICAL CHARACTERISTICS AND ILLNESS OUTCOMES (cases only)
# =============================================================================
cases <- filter(dd, Disease_Status == "Case") %>% droplevels()
hosp_by <- function(v) cases %>% group_by(Group = .data[[v]]) %>%
  summarise(Count = sum(Hospitalized == "Yes"), Denominator = n(), .groups = "drop") %>%
  mutate(Characteristic = paste0("Hospitalized: ", Group)) %>% select(-Group)
table8 <- bind_rows(
  tibble(Characteristic = c("Hospitalized", "Not hospitalized", "Recovered",
                            "Recovered/discharged", "Recorded deaths"),
         Count = c(sum(cases$Hospitalized == "Yes"), sum(cases$Hospitalized == "No"),
                   sum(cases$Illness_Outcome == "Recovered"),
                   sum(cases$Illness_Outcome == "Recovered/discharged"),
                   sum(grepl("death|died", tolower(cases$Illness_Outcome)))),
         Denominator = nrow(cases)),
  hosp_by("Age_Group"), hosp_by("Sex")) %>%
  mutate(Percent = round(100 * Count / Denominator, 2))
save_table(table8, "Table8_Hospitalization_and_Outcomes.csv")

# =============================================================================
# TASKS 8-9 - Interpretation, recommendations and limitations are written in
# the technical report (reports/). Key reminders: sample case proportions are
# not attack rates; associations in a synthetic sample do not show causation.
# =============================================================================
sessionInfo()
