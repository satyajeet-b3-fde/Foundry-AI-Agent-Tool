# AI Agent: Retail Insights Agent on Microsoft Foundry

A hands-on demo of an **AI agent** built in **Microsoft Foundry** with two built-in tools:

- **Code Interpreter**: runs Python in a sandbox to analyse `sales_data.csv` and draw charts
- **Web Search**: pulls live market information, with source citations

Business use case: *Contoso Retail* (a fictional retailer) wants quick answers about its sales,
plus market context, without waiting for an analyst.

## What's in this repo

| Path | What it is |
|---|---|
| `AI-Agent.pptx` | Presentation: AI agent introduction, use case, architecture, lab screenshots, takeaways, Q&A |
| `AI-Agent-Test-Guide.pdf` | Step-by-step test guide: agent instructions, 10 test prompts with expected results |
| `lab/sales_data.csv` | Sample sales data (Jul-Nov 2026, 2 regions, 2 categories) |
| `lab/create_agent.py` | Uploads the CSV and creates the agent with Code Interpreter + Web Search |
| `lab/run_agent.py` | Sends a question to the agent and prints the answer, tool calls and saved charts |
| `lab/build_deck.js` | Rebuilds the PPT (pptxgenjs) |
| `lab/build_test_guide.py` | Rebuilds the PDF test guide (reportlab) |

## Architecture

```
Retail manager
     |  question                         answer + chart + citations
     v                                              ^
Foundry playground / Python SDK  ------------------+
     |
     v
Microsoft Foundry project
  Foundry Agent Service  ->  retail-insights-agent (instructions + conversation)
        |                         |
        |                         +--> Code Interpreter (Python sandbox, sales_data.csv)
        |                         +--> Web Search (live web, citations)
        v
  gpt-5.4-mini (Global Standard deployment)
```

Authentication is keyless: Microsoft Entra ID through `DefaultAzureCredential`, with the
**Foundry User** role on the Foundry resource.

## Prerequisites

- An Azure subscription and a Microsoft Foundry project
- A model deployment, such as `gpt-5.4-mini`
- Python 3.10+ and the Azure CLI

## Quick start

### Option A: Foundry portal (no code)

1. Open https://ai.azure.com, then your project, then **Agents** > **New agent**.
2. Choose the model and paste these instructions:
   ```
   You are a Retail Insights Agent for Contoso Retail. Use Code Interpreter to analyse
   the uploaded sales_data.csv: compute totals, month-over-month growth and create clear
   charts. Use Web Search for current market trends and cite your sources. Finish with
   3 short, actionable recommendations.
   ```
3. Go to **Tools** > **Add** and switch on **Web search** and **Code interpreter**.
4. Click **Upload files** and attach `lab/sales_data.csv`.
5. Click **Save**, then test in the **Playground** with the prompts in `AI-Agent-Test-Guide.pdf`.

### Option B: Python SDK

```powershell
pip install azure-ai-projects azure-identity
az login
$env:PROJECT_ENDPOINT = "https://<resource>.services.ai.azure.com/api/projects/<project>"

cd lab
python create_agent.py                      # upload CSV + create agent
python run_agent.py                         # default business question
python run_agent.py "Show total revenue by category from sales_data.csv."
```

## Sample test prompts

| Prompt | Tool | Expected |
|---|---|---|
| Show total revenue by category from sales_data.csv. | Code Interpreter | Electronics $4,268,800; Home $1,208,900 |
| Calculate month-over-month revenue growth for all months. | Code Interpreter | Nov vs Oct +20.5% |
| What is the latest NRF forecast for US holiday retail sales? Cite your source. | Web Search | Answer cites nrf.com |
| What was our revenue in December 2026? | None | Says there is no December data; must not answer "$0" |

The full list of 10 prompts is in `AI-Agent-Test-Guide.pdf`.

## Rebuild the deck and the guide (optional)

These scripts need the screenshots in `lab/screenshots/` and the agent's chart PNG.
They are not in the repo, because both are already embedded in the PPT and PDF.

```powershell
cd lab
npm install pptxgenjs react-icons react react-dom sharp
node build_deck.js
pip install reportlab
python build_test_guide.py
```

## Cost and clean-up

There is no hourly charge. You pay per model token, per Code Interpreter session and per web search.
Web Search uses Web IQ under separate terms, and its data leaves the Azure compliance boundary,
so don't put confidential data in web-search prompts.

To delete the Azure resources:

```powershell
az group delete -n <your-resource-group> --yes --no-wait
```
