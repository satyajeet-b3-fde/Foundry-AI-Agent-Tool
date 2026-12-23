"""Create the Retail Insights Agent in Microsoft Foundry with two built-in tools:
Code Interpreter (data analysis + charts) and Web Search (live market context)."""
import os
from azure.identity import DefaultAzureCredential
from azure.ai.projects import AIProjectClient
from azure.ai.projects.models import (PromptAgentDefinition, CodeInterpreterTool,
                                      AutoCodeInterpreterToolParam, WebSearchTool)

ENDPOINT = os.environ.get("PROJECT_ENDPOINT",
    "https://fd-ai-agent-19028.services.ai.azure.com/api/projects/ai-agent-project")

project = AIProjectClient(endpoint=ENDPOINT, credential=DefaultAzureCredential())
openai = project.get_openai_client()

# 1. Upload the sales data so Code Interpreter can read it
with open("sales_data.csv", "rb") as f:
    file = openai.files.create(file=f, purpose="assistants")
print("Uploaded file:", file.id)

# 2. Create the agent (a new version each run)
agent = project.agents.create_version(
    agent_name="retail-insights-agent",
    definition=PromptAgentDefinition(
        model="gpt-5.4-mini",
        instructions=(
            "You are a Retail Insights Agent for Contoso Retail. "
            "Use Code Interpreter to analyse the uploaded sales_data.csv: compute totals, "
            "month-over-month growth and create clear charts. "
            "Use Web Search for current market trends and cite your sources. "
            "Finish with 3 short, actionable recommendations."),
        tools=[
            CodeInterpreterTool(container=AutoCodeInterpreterToolParam(file_ids=[file.id])),
            WebSearchTool(),
        ],
    ),
)
print(f"Agent created: {agent.name} v{agent.version}")
