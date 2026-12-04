# R 분석 프로젝트 관행 — 구조·표·결측·R 함정·인과추론

> 템플릿 `CLAUDE.md.template` 의 R 절이 가리키는 파일입니다. 연구실 정본에서 생성되며, 직접 고치지 말고
> 각자의 정본으로 복사해 쓰십시오.

## Project Organization Pattern (Simple)

Scripts are numbered sequentially and self-contained. Preferred naming order:

```
01_data_import
02_variables            # Variable definition (exposure, outcome, confounders, DAG)
03_selection             # Participant selection / filtering + flowchart
04_descriptive           # Table 1 + exposure/outcome distributions
05_assumptions           # Identification assumptions, diagnostics (GPS, positivity, SL)
06_main_analysis         # Primary analysis (each script generates its own figures/tables)
07_secondary             # Secondary analyses (07_2_subgroup, 07_3_dose_response, etc.)
08_sensitivity           # Sensitivity analyses (08_2_ss1, 08_3_ss2, etc.)
09_attrition             # Attrition / selection bias analysis
...
```

Design principles:
- Each script generates its own figures/tables — no separate "report" script needed
- Diagnostics belong with the analysis they diagnose (MI diagnostics inside MI script, etc.)
- Sub-steps use suffixed numbers: `07_2_subgroup.R`, `08_3_ss6_wavepair.R`

Rules:
- R scripts live in a subfolder named `R/`
- **Every project must have a `.Rproj` file at the project root** for RStudio project detection and reproducibility
- **All paths must be relative to the project root — never use absolute paths (a drive letter or `/home/...` at the start) or `setwd()` with absolute paths.** Use a `PROJ_ROOT` detection pattern in `00_config.R` (or `00_setup.R`) that finds the project root via `.Rproj` or `CLAUDE.md` marker files, then constructs all paths as `file.path(PROJ_ROOT, ...)`. This ensures the code runs on any machine without path edits.
- Every project must have a **`variable_mapping.csv`** in `output/tables/` documenting all variables used in analysis: concept, raw variable name/pattern, waves available, coding/cutoffs, and notes. Create this during or immediately after the data preparation step. Keep it updated when variables are added, recoded, or dropped.
- Scripts communicate via intermediate files (`.csv` or `.rda`) — no in-memory passing between scripts
- Each script picks up the latest intermediate file by mtime — no hardcoded dates
- Outputs are versioned by run date; old outputs are preserved, not overwritten
- A master runner (`run_pipeline.R`) in `R/` calls each script via `source()` with `tryCatch()`
- Sensitivity or supplementary analyses get suffixed numbers (e.g., `05_2_sensitivity.r`) or separate scripts
- For multi-session projects, create a `SESSION_LOG.md` at the project root as a transient handoff document (what was done, what's pending, technical gotchas). Keep `CLAUDE.md` for stable project-level information only. Delete or archive `SESSION_LOG.md` after the project is complete.
- **Session handoff rule:** At the end of any non-trivial session, **always** create or update `SESSION_LOG.md` with: (1) what was done this session, (2) what's pending/next steps, (3) data files kept and why, (4) technical notes (paths, env gotchas). This ensures the next session (or a different AI) can resume without re-investigation.

**PROJ_ROOT detection template (for `00_config.R`):**
```r
.find_proj_root <- function() {
  candidates <- c(getwd(), file.path(getwd(), ".."))
  for (d in candidates) {
    d <- normalizePath(d, mustWork = FALSE)
    if (length(list.files(d, pattern = "\\.Rproj$")) > 0 ||
        file.exists(file.path(d, "CLAUDE.md"))) {
      return(d)
    }
  }
  normalizePath(file.path(getwd(), ".."), mustWork = FALSE)
}
PROJ_ROOT <- .find_proj_root()
if (basename(getwd()) != "R" && dir.exists(file.path(PROJ_ROOT, "R"))) {
  setwd(file.path(PROJ_ROOT, "R"))
}
```

**Directory structure for every new project:**
```
project_root/
├── project_name.Rproj
├── R/
│   ├── 00_config.R            # PROJ_ROOT detection + paths
│   ├── run_pipeline.R         # Master runner
│   ├── 01_data.R              # Load + merge raw data
│   ├── 02_variables.R         # Variable definitions + DAG
│   ├── 03_selection.R         # Filtering + flowchart
│   ├── 04_descriptive.R       # Table 1 + distributions
│   ├── 05_assumptions.R       # Positivity, GPS, SL diagnostics
│   ├── 06_main.R              # Primary analysis
│   ├── 07_subgroup.R          # Secondary (07_2_, 07_3_, ...)
│   ├── 08_sensitivity.R       # Sensitivity (08_2_, 08_3_, ...)
│   ├── 09_attrition.R         # Attrition analysis
│   └── ...
└── Output/
    ├── tables/
    └── figures/
```

---

## Project Organization Pattern (Full Pipeline — for model development / multi-cohort studies)

Use this pattern when the project involves: training + validation cohorts, multiple derived scores/clocks, model serialization, or ≥7 pipeline steps. Reference implementation: a biological-age model project.

### Script Naming Convention

```
00_setup.R               # Shared utilities, paths, packages (sourced by all)
01_data_import.R         # Download/parse raw data → data/raw/
02_clean.R               # Merge, recode, filter → data/processed/*_clean_*.rds
03–04_*.R                # Compute derived scores (e.g., PhenoAge, AnthropoAge)
05_model_train.R         # Train model on training cohort → *_model_*.rds
06_model_validate.R      # Apply model to validation cohort → *_final_*.rds
07_main_analysis.R       # Primary analysis (Cox, classification, etc.)
08_tables_figures.R      # Publication tables & figures
09_sensitivity.R         # Sensitivity, subgroup, additional analyses
run_all.R                # Master pipeline runner
```

### Rules

- Every script starts with `source("R/00_setup.R")`
- Scripts communicate **only** via date-stamped `.rds` files in `data/processed/`
- `latest_file(dir, pattern)` auto-selects newest matching file — no hardcoded dates
- Master runner (`run_all.R`) calls each script via `source()` wrapped in `tryCatch()`
- Suffixed numbers for sub-steps: `05_2_sensitivity.R`

### 00_setup.R Template

```r
proj_dir    <- detect_proj_dir()
data_dir    <- file.path(proj_dir, "data")
raw_dir     <- file.path(data_dir, "raw")
proc_dir    <- file.path(data_dir, "processed")
output_dir  <- file.path(proj_dir, "output")
tables_dir  <- file.path(output_dir, "tables")
pub_dir     <- file.path(output_dir, "tables", "publication")
figures_dir <- file.path(output_dir, "figures")

stamp <- format(Sys.Date(), "%y%m%d")

excel_name  <- function(file) paste0(file, "_", stamp, ".xlsx")
rds_name    <- function(file) paste0(file, "_", stamp, ".rds")
latest_file <- function(dir, pattern) {
  files <- list.files(dir, pattern = pattern, full.names = TRUE)
  if (length(files) == 0) stop("No files matching '", pattern, "' in ", dir)
  files[which.max(file.mtime(files))]
}

## ---- intermediate I/O: single source of truth (proc_dir), drift-proof ----
## Scripts NEVER write .RData/.rds intermediates to output_dir. Use these helpers so the
## directory cannot drift. envir = parent.frame() preserves save()/load() named-object semantics
## (objects resolved in / loaded into the CALLING script's environment — pass named vars, e.g.
## save_step(df03, name = "df_step03"); a bare expression like save_step(data.frame(...)) fails,
## which is R's save() limitation, not the helper).
step_path <- function(name) file.path(proc_dir, paste0(name, "_", stamp, ".RData"))
save_step <- function(..., name) {
  f <- step_path(name); save(..., file = f, envir = parent.frame())
  message("Saved: ", f); invisible(f)
}
load_step <- function(pattern) {
  f <- latest_file(proc_dir, pattern); load(f, envir = parent.frame())
  message("Loaded: ", basename(f)); invisible(f)
}
## guard: intermediates must not leak into output/ (output/ = tables + figures only)
.stray <- list.files(output_dir, pattern = "^df_step.*\\.RData$|_(clean|score|model|final)_.*\\.rds$")
if (length(.stray)) warning("intermediate files found in output/ (belong in data/processed/): ",
                            paste(.stray, collapse = ", "))
```

**Directory contract (NON-NEGOTIABLE):** `data/processed/` = intermediates (date-stamped `.RData`/`.rds`),
`output/` = **코드가 다시 만들어내는 것**(표·그림), `logs/` = run logs.
저작물(원고·발표덱·포스터·투고 패키지)은 `output/` 밑에 **두지 않는다** — 아래 「저작물 폴더」 절.
Never write intermediates or logs into `output/`. Define `proc_dir` in setup and route all
intermediate I/O through `save_step()`/`load_step()` so a script cannot silently write to the wrong
place; the guard above flags leaks on every source. (2026-07-12, one project: `proc_dir` was defined
but unused — 27 sites wrote/read `df_step*.RData` in `output/` — fixed by routing through helpers.)

**Build-script portability:** Python build scripts (research brief / manuscript totale / PPT) compute
`ROOT` from their own location — `ROOT = str(Path(__file__).resolve().parents[N])` (N = depth below
root) — and NEVER hardcode an absolute machine path. This keeps them runnable on any machine and
from any cwd. Verify by rebuilding after the change.

### Directory Structure

```
project_root/
├── R/
│   ├── 00_setup.R
│   ├── 01–09_*.R
│   └── run_all.R
├── data/
│   ├── raw/                   # Downloaded source data (cached)
│   └── processed/             # Date-stamped intermediate RDS
│       ├── *_clean_YYMMDD.rds
│       ├── *_model_YYMMDD.rds
│       └── *_final_YYMMDD.rds
├── output/                    # 지워도 되는 것 — run_all.R 이 되살린다
│   ├── tables/
│   │   └── publication/       # Manuscript-ready tables (.xlsx)
│   └── figures/               # Publication plots (.png, 300 dpi)
└── manuscript/                # 저작물. presentation/ poster/ submission/ 도 최상위
```

### Data Flow

```
01 → raw/*.rds
02 → processed/*_clean_*.rds
03–04 → processed/*_score_*.rds (cumulative columns)
05 → processed/*_model_*.rds (trained model as named list)
06 → processed/*_final_*.rds (all scores + classifications)
07 → output/tables/*.xlsx
08 → output/tables/publication/*.xlsx + output/figures/fig*.png
09 → output/tables/publication/tableS*.xlsx + output/figures/figS*.png
```

### Model Object Convention

Store trained models as a named list in a single `.rds`:
```r
model <- list(
  fit_M = model_object, fit_F = model_object,  # sex-stratified fits
  selected_vars = character_vector,
  formula = formula_object,
  inv_params_M = list(s, b0, b1),              # inversion parameters
  var_map = data.frame(...)                     # variable mapping
)
saveRDS(model, file.path(proc_dir, rds_name("model")))
```

### Publication Output Naming

- Main: `main_table1_*`, `fig1_*`, `fig2_*`
- Supplementary: `tableS1_*`, `figS1_*`
- All date-stamped


## Publication Table Pattern

When building regression/summary tables for manuscripts, use the `header_row` + `build_row` pattern:

```
Variable                    Crude              Model 1 (adjusted)
Active use
  No                        1.00 (ref)         1.00 (ref)
  Yes                       1.xx (x.xx-x.xx)*  1.xx (x.xx-x.xx)*
```

**Helper functions:**
```r
header_row <- function(label, col_names = c("Variable", "Crude", "Model 1 (adjusted)")) {
  out <- as.data.frame(matrix("", nrow = 1, ncol = length(col_names)))
  names(out) <- col_names
  out[[1L]] <- label
  out
}

build_row <- function(label, crude_str, adj_str) {
  data.frame(
    Variable = label,
    Crude = crude_str,
    `Model 1 (adjusted)` = adj_str,
    stringsAsFactors = FALSE, check.names = FALSE
  )
}

# Assemble:
table_formatted <- do.call(rbind, list(
  header_row("Active use"),
  build_row("  No",  crude_no,  adj_no),
  build_row("  Yes", crude_yes, adj_yes)
))
```

**RData standalone fallback:** when a table script may be run from a saved `.RData` without the full pipeline, add fallbacks for objects only defined upstream:
```r
if (!exists("Zvar")) {
  Zvar <- c("sex", "age", "edu", ...)  # project-specific default
}
```


## Missing Data

- Default approach: **complete case analysis** — exclusions applied in the filtering step and documented in the STROBE flowchart
- Any deviation (e.g., imputation, sensitivity with missing indicators) must be explicitly specified

### Multiple Imputation Diagnostics Checklist

When writing MI code (`mice` or equivalent), **always include diagnostics in the same script** so they are produced in one pass — do not defer to a separate diagnostics script.

Required outputs for Q1 journal supplement:

1. **Missingness summary table** — variable name, publication label, N observed, N missing, % missing. Save as CSV/xlsx.
2. **Save `mice` object as RDS** — enables later diagnostics without re-running imputation.
3. **Trace plots (convergence)** — plot mean and SD across iterations for each chain, for key imputed variables. Chains should mix well (no trend, overlap). Save as PNG.
4. **Density plots (observed vs imputed)** — overlay observed (blue) and imputed (red/orange) distributions for continuous variables. Large distribution shifts signal model misspecification. Save as PNG.
5. **FMI (Fraction of Missing Information)** — report from pooled estimates. If FMI < 0.5, m=5 is adequate; if FMI >= 0.5, increase m (rule of thumb: m >= 100*FMI).

Key implementation notes:
- Use `quickpred(mincor = 0.1)` for predictor matrix in high-dimensional settings
- Cast factors explicitly before imputation (binary, categorical, ordinal)
- For trace plots, extract from `mice_obj$chainMean` / `mice_obj$chainVar` (dimensions: `[variable, iteration, imputation]`)
- For density plots, pool imputed values across all m imputations via `mice_obj$imp[[var]]`

---

## Analysis Defaults

- Survey-weighted methods (`survey` package: `svyglm`, `svycoxph`) when working with NHANES
- Report crude, Model 1, Model 2 in regression tables
- Age stratification is common — check which cutpoints apply per project
- Prefer `writexl` / `openxlsx` for Excel output
- **난수를 쓰는 단계는 시드를 박는다.** MI(`mice`), 부트스트랩, SuperLearner/TMLE의 CV fold,
  `sample()` — 시드가 없으면 같은 코드가 같은 숫자를 내지 않는다. 스크립트 상단에 `set.seed()`를
  두고 그 값을 로그에 남긴다. 원고에 실린 숫자를 다시 만들지 못하면 코드를 공개해도 재현이 아니다.
- **Rscript 를 여러 개 동시에 띄울 때(`xargs -P N`·루프 fan-out) N 은 코어 수가 아니라 «남은 RAM ÷ 작업 하나의 RAM»으로 정한다.**
  이 기기는 여러 세션이 메모리를 같이 쓴다 — 2026-11-07 `-P 18`(nproc)로 1.3 GB 작업 29개를 띄워 RAM 이 바닥나고 다른 세션 계산이 죽었다.
  작업 하나를 먼저 돌려 크기를 재고, 남은 RAM 의 절반 안에서 N 을 고른다. 스레드 캡은 [[r-technical-gotchas]] 「Rscript를 N개 동시에」.

---

## Known R Pitfalls

- **Do not use `dplyr::coalesce`** — causes crashes. Use base R alternatives instead:
  ```r
  # Instead of coalesce(x, y):
  ifelse(is.na(x), y, x)
  # or
  x[is.na(x)] <- y[is.na(x)]
  ```

- **Closure scoping in `for` loops** — when creating functions inside a `for` loop, the loop variable is captured by reference. All iterations silently use the last value. Fix with an IIFE (Immediately Invoked Function Expression) + `force()`:
  ```r
  # WRONG — all shift_fn will use the final value of d and max_val:
  for (d in deltas) {
    shift_fn <- function(data, trt) pmin(data[[trt]] + d, max_val)
  }

  # CORRECT — each iteration gets its own copy:
  for (d in deltas) {
    shift_fn <- (function(dd, mx) {
      force(dd); force(mx)
      function(data, trt) pmin(data[[trt]] + dd, mx)
    })(d, max_val)
  }
  ```
  This applies to any pattern where closures are generated in loops: `lapply` with factory functions, custom shift/link functions for `lmtp`, callbacks, etc.

- **Duplicate column names in SuperLearner / lmtp** — if a variable list passed to `lmtp_tmle()` (e.g., `time_vary`, `baseline`) contains duplicate column names, `predict.SuperLearner` fails with the cryptic error `[.data.frame(newdata, , object$varNames): undefined columns selected`. The error gives no hint about duplicates. Common cause: building variable vectors by concatenation where a name already exists (e.g., `c(l_cols(6), "dep_cesd_t6")` when `l_cols()` already includes `dep_cesd`). Always check `duplicated()` on variable lists before passing to lmtp/SuperLearner.

- **Named vector propagation in arithmetic** — when a function returns a named scalar (e.g., `c(est = 0.297)`), arithmetic on it preserves the name. Then `c(stat = named_scalar)` produces `stat.est = 0.297` instead of `stat = 0.297`. Downstream `sapply(results, "[", "stat")` returns NA silently. Fix: use `unname()` at the top of any function that receives values from external sources and does arithmetic on them:
  ```r
  wald_test <- function(est1, se1, est2, se2) {
    est1 <- unname(est1); se1 <- unname(se1)
    est2 <- unname(est2); se2 <- unname(se2)
    diff <- est1 - est2
    # ...
  }
  ```

- **`svykm` on large NHANES (N>15,000): NEVER use `se = TRUE`** — it crashes R on memory with multi-cycle survey designs. This has caused repeated session failures. Two safe alternatives:
  - **For plots only** (no manual `$time`/`$surv` extraction): use `survfit()` with survey weights. This is fast and reliable:
    ```r
    km <- survfit(Surv(time, event) ~ group, data = df, weights = WTMECALL)
    plot(km, conf.int = FALSE, col = c("blue", "red"))
    ```
  - **For CIs**: use `svykm(se = FALSE)` + PSU bootstrap (1000 reps). Note that `se = FALSE` returns an `approxfun` closure, NOT a list — `$time`/`$surv` will be NULL. Use `plot.svykm()` directly or the bootstrap approach.
  - `svykm(se = TRUE)` is only safe on small datasets (N<5,000). On large NHANES it will segfault or exhaust memory.

- **Em-dash / Unicode in `cat()` on Windows R** — `cat("text — more text")` with UTF-8 em-dashes (U+2014) can crash the R parser on Windows, especially after many warnings have accumulated from packages like SuperLearner. The error is cryptic: `unexpected symbol in "...)ull"`. Fix: always use plain ASCII dashes (`-` or ` - `) in `cat()` strings on Windows. This also applies to other Unicode characters in diagnostic messages.

---

## Causal Inference Patterns

### Interaction tests for stratified causal estimates
When running stratified TMLE (or any causal estimator) and reporting effect modification, use formal interaction tests:
- **Binary modifier (2 strata):** Wald test: `z = (est1 - est2) / sqrt(SE1^2 + SE2^2)`, p = 2-sided normal
- **3+ level modifier:** Cochran's Q test: `Q = sum((est_k - est_pooled)^2 / SE_k^2)`, df = K-1, chi-squared

Both assume independent strata (separate TMLE fits). Always `unname()` inputs.

### E-value for continuous outcomes
Convert mean difference to approximate RR, then compute E-value:
```r
# VanderWeele & Ding (2017): RR ≈ exp(0.91 * MD / SD_pooled)
rr <- exp(0.91 * mean_diff / sd_outcome)
evalue <- rr + sqrt(rr * (rr - 1))
# For CI bound: if RR_lo < 1, E-value = 1 (effect could be null)
```

### Focused runner scripts for expensive re-runs
When a pipeline has steps that take 10+ minutes (e.g., TMLE with SuperLearner), create standalone `_run_*.R` scripts that load cached results and re-run only the needed section. Prefix with `_` to distinguish from numbered pipeline scripts. These are not called by `run_pipeline.R`.
