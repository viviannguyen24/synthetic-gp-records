# Synthetic longitudinal Dutch general practice records

This repository contains the code, settings and output of a master's thesis on generating synthetic longitudinal Dutch general practice (GP) records with a large language model (GPT-5.6).

The records were generated from a patient configuration. Their quality was assessed with technical checks, an LLM-based assessment and face validity by a GP in training. After one automated repair round, documentation noise was added. The final records were tested in a question answering benchmark.

**All records are synthetic. No real patient data were used.**

## Folders

| Folder | Contents |
|---|---|
| `Final 10 records/` | The ten final records |
| `PILOT/` | The pilot records of both pipelines, their documentation noise logs and the results of the technical checks and LLM-based assessment. The pilot records were generated with an earlier version of the code. The prompt was adjusted after the pilot. |
| `Records before repair round/` | The records before the automated repair round, with the results of the first LLM-based assessment. The technical checks were only applied to the final records. |
| `Documentation noise logs/` | All changes made by the documentation noise module |
| `Evaluation framework results/` | Results of the technical checks and the LLM-based assessment |

## Files

| File | Description |
|---|---|
| `patient_settings_1.xlsx` – `patient_settings_10.xlsx` | Patient configuration for each record |
| `generate_soep_epd_zonder_ruis.py` | Generates the records (one-shot pipeline) |
| `generate_soep_epd_meerdere_agents_zonder_checks.py` | Generates the records (multi-agent pipeline, used in the pilot only) |
| `quality_checks_complete.py` | Technical checks |
| `LESA_referentiewaarden.xlsx` | Laboratory reference values used in the technical checks |
| `llm_checks.py` | LLM-based assessment |
| `Checklist_compleet.xlsx` | All assessment criteria |
| `verbeter_dossiers.py` | Automated repair of failed criteria |
| `verbeter_cyclus.py` | Runs the repair round: LLM-based assessment, repair and reassessment |
| `voeg_ruis_toe.py` | Adds documentation noise to the records |
| `ruis_settings.xlsx` | Settings for the documentation noise module |
| `beschrijvende_statistiek.py` | Calculates the descriptive statistics |
| `beschrijvende_statistiek.xlsx` | Output of the descriptive statistics |
| `Benchmark.xlsx` | Benchmark questions, reference answers, model answers and scores |

## Order of use

1. Fill in a patient configuration (`patient_settings_*.xlsx`).
2. Generate the record with the one-shot pipeline: `python generate_soep_epd_zonder_ruis.py --instellingen patient_settings_1.xlsx`.
3. Run the repair round (`verbeter_cyclus.py`). This script runs the LLM-based assessment (`llm_checks.py`) or uses an existing result of it. It then repairs failed criteria (`verbeter_dossiers.py`) and assesses the records again.
4. Run the technical checks on the repaired records (`quality_checks_complete.py`).
5. Add documentation noise (`voeg_ruis_toe.py`).

## Requirements

- Python 3.14
- Python packages: `pandas`, `openpyxl`, `pydantic`, `openai` (and `openai-agents` for the multi-agent pipeline of the pilot)
- An OpenAI API key. The scripts ask for the key when they start. Paste it in the terminal and press Enter. The key is not saved.

## Citation

If you use this code or these records, please cite the thesis:

Nguyen V. A customizable LLM-based method for generating synthetic longitudinal Dutch general practice records. Master's thesis, Erasmus University Rotterdam, 2026.

Supervisors: Yannick ter Heerdt and Reinier van Linschoten
