# Insurance KPI Ontology Mapping Tool

This package contains a FastAPI backend and React/Vite frontend for mapping actuarial report KPIs to a Life & Annuity actuarial reserving KPI ontology.

This updated build uses a **formula-first, domain-aware scoring engine** and can also use an LLM/API when configured.

Key changes in this build:

- Produces a full `Formula_Mapping` sheet with every report KPI × every ontology KPI row.
- Produces `Best_5_Matches` with the top five ontology candidates per report KPI.
- Uses formula logic as the primary score driver.
- Uses KPI name and definition as secondary support.
- Extracts only formula-based actuarial KPI columns from report JSONs.
- Excludes raw fields, dates, labels, dimensions, product fields, policy IDs, metadata, lineage, and sample values from the main output.
- Does **not** require a hosted API key to run. Without an API key, the backend uses deterministic actuarial domain scoring.
- If an OpenAI-compatible/Azure/Ollama endpoint is configured, the backend can refine the top candidate scores/rationales with an LLM.

## Folder structure

```text
insurance_kpi_ontology_tool/
  backend/
    main.py
    pipeline.py
    requirements.txt
    .env.example
    sample_inputs/
  frontend/
    src/
    package.json
  README.md
```

## Backend setup

```powershell
cd insurance_kpi_ontology_tool/backend
python -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip setuptools wheel
pip install -r requirements.txt
copy .env.example .env
```

Run backend:

```powershell
uvicorn main:app --reload --port 8000
```

Health check:

```text
http://localhost:8000/api/health
```

## Optional LLM/API setup

The tool runs without an API key. To use LLM refinement, edit `backend/.env`.

### OpenAI or compatible endpoint

```env
LLM_PROVIDER=openai
OPENAI_API_KEY=your_key_here
OPENAI_BASE_URL=https://api.openai.com/v1
OPENAI_MODEL=gpt-4o-mini
LLM_TEMPERATURE=0
LLM_BATCH_SIZE=5
```

### Ollama local endpoint

```env
LLM_PROVIDER=openai
OPENAI_API_KEY=ollama
OPENAI_BASE_URL=http://localhost:11434/v1
OPENAI_MODEL=qwen2.5:7b-instruct
LLM_TEMPERATURE=0
LLM_BATCH_SIZE=5
```

### Azure OpenAI

```env
LLM_PROVIDER=azure_openai
AZURE_OPENAI_API_KEY=your_key_here
AZURE_OPENAI_ENDPOINT=https://your-resource-name.openai.azure.com/
AZURE_OPENAI_API_VERSION=2024-10-21
AZURE_OPENAI_DEPLOYMENT=your_deployment_name_here
```

For Azure, `AZURE_OPENAI_DEPLOYMENT` must be the deployment name created in Azure AI Foundry / Azure OpenAI Studio.

## Frontend setup

Open a second terminal:

```powershell
cd insurance_kpi_ontology_tool/frontend
npm.cmd install
npm.cmd run dev
```

Open:

```text
http://localhost:5173
```

## Running the tool

Upload:

1. `report_a.json`
2. `report_b.json`
3. `life_annuity_actuarial_reserving_kpi_ontology.xlsx`

Then click **Run Mapping**.

## Output

The backend generates:

```text
final_output_with_all_steps.xlsx
```

Important sheets:

1. `Formula_Mapping` — full Cartesian comparison with exactly the requested eight columns.
2. `Best_5_Matches` — top five ontology matches per report KPI.
3. `1. Summary` — counts and run mode.
4. `2. All Comparisons` — UI-compatible full comparison sheet with score/rationale fields.
5. `3. Best Mapping` — best ontology match per report KPI.
6. `4. Common Ontology` — ontology KPIs mapped by multiple report scopes.
7. `5. Step4 Definition Validation`
8. `6. Step5 Pairwise Check`
9. `LLM Pairwise Formula Check`
10. `Extracted_Report_KPIs`
11. `Quality_Checks`
12. `Methodology`
13. Report-wise mapped/missing ontology sheets.

For the provided sample inputs, expected key counts are:

```text
Extracted report KPIs: 37
Ontology KPIs: 98
Formula_Mapping rows: 3,626
Best_5_Matches rows: 185
Best Mapping rows: 37
```

## Validate the sample run

```powershell
cd insurance_kpi_ontology_tool/backend
python validate_sample.py
```

Expected output includes:

```text
mode: domain_formula_scoring
Formula_Mapping actual 3626 ok True
Best_5_Matches actual 185 ok True
3. Best Mapping actual 37 ok True
```

## Troubleshooting

If the UI says pipeline failed, the backend writes the traceback to:

```text
backend/runs/<run_id>/outputs/error_traceback.txt
```

For API/LLM mode, check:

- API key is present.
- `OPENAI_BASE_URL` is correct for OpenAI-compatible providers.
- `AZURE_OPENAI_DEPLOYMENT` is the Azure deployment name, not just the model name.
- Ollama is running if using `http://localhost:11434/v1`.
