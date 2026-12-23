"""Ask the Retail Insights Agent a business question and print the answer + tool calls."""
import os, sys
from azure.identity import DefaultAzureCredential
from azure.ai.projects import AIProjectClient

ENDPOINT = os.environ.get("PROJECT_ENDPOINT",
    "https://fd-ai-agent-19028.services.ai.azure.com/api/projects/ai-agent-project")
QUESTION = sys.argv[1] if len(sys.argv) > 1 else (
    "Analyse our Jul-Nov 2026 sales: total revenue by category, month-over-month growth, "
    "and a line chart of revenue by category. Then search the web for the latest "
    "US holiday retail sales forecast and tell me what it means for our Q1 plan.")

project = AIProjectClient(endpoint=ENDPOINT, credential=DefaultAzureCredential())
openai = project.get_openai_client()

conversation = openai.conversations.create()
response = openai.responses.create(
    conversation=conversation.id,
    input=QUESTION,
    extra_body={"agent_reference": {"name": "retail-insights-agent", "type": "agent_reference"}},
)

print("USER:", QUESTION, "\n")
for item in response.output:
    if item.type == "code_interpreter_call":
        print("[tool] code_interpreter ran Python:\n", (item.code or "")[:600], "\n")
    elif item.type == "web_search_call":
        print("[tool] web_search:", getattr(item.action, "query", ""), "\n")
print("AGENT:", response.output_text)

# Save any chart images the code interpreter produced
for item in response.output:
    if item.type == "message":
        for c in item.content:
            for a in getattr(c, "annotations", []) or []:
                if a.type == "container_file_citation":
                    data = openai.containers.files.content.retrieve(file_id=a.file_id, container_id=a.container_id)
                    open(a.filename, "wb").write(data.read()); print("Saved chart:", a.filename)
