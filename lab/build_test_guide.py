"""Builds AI-Agent-Test-Guide.pdf: setup, agent instructions, test prompts with expected results."""
from pathlib import Path
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, Preformatted,
                                SimpleDocTemplate, Spacer, Table, TableStyle)

HERE = Path(__file__).resolve().parent
OUT = HERE.parent / "AI-Agent-Test-Guide.pdf"
INDIGO, PURPLE, LIGHT = colors.HexColor("#1A1446"), colors.HexColor("#6B3FD8"), colors.HexColor("#F3F0FC")

ss = getSampleStyleSheet()
H1 = ParagraphStyle("H1", parent=ss["Title"], textColor=INDIGO, fontSize=26, leading=30, alignment=TA_LEFT, spaceAfter=6)
H2 = ParagraphStyle("H2", parent=ss["Heading2"], textColor=PURPLE, fontSize=15, leading=19, spaceBefore=12, spaceAfter=6)
H3 = ParagraphStyle("H3", parent=ss["Heading3"], textColor=INDIGO, fontSize=12, leading=15, spaceBefore=8, spaceAfter=4)
B = ParagraphStyle("B", parent=ss["BodyText"], fontSize=10.5, leading=14.5)
SM = ParagraphStyle("SM", parent=B, fontSize=9, leading=12)
CELL = ParagraphStyle("CELL", parent=B, fontSize=9, leading=12)
CODE = ParagraphStyle("CODE", fontName="Courier", fontSize=9, leading=12, textColor=colors.HexColor("#1E1B33"),
                      backColor=LIGHT, borderPadding=8, leftIndent=8, rightIndent=8, spaceBefore=4, spaceAfter=10)


def code(text):
    return Preformatted(text, CODE)


def table(rows, widths, head=True):
    data = [[Paragraph(str(c), CELL) for c in r] for r in rows]
    t = Table(data, colWidths=widths, repeatRows=1 if head else 0)
    style = [("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D5D0EA")),
             ("VALIGN", (0, 0), (-1, -1), "TOP"),
             ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5)]
    if head:
        style += [("BACKGROUND", (0, 0), (-1, 0), INDIGO), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white)]
        data[0] = [Paragraph(f"<font color='white'><b>{c}</b></font>", CELL) for c in rows[0]]
        t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle(style))
    return t


def shot(name, width=17 * cm, caption=None):
    img = Image(str(HERE / "screenshots" / name), width=width, height=width * 900 / 1600)
    parts = [img]
    if caption:
        parts.append(Paragraph(f"<i>{caption}</i>", SM))
    return KeepTogether(parts + [Spacer(1, 8)])


def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#8C89A6"))
    canvas.drawString(2 * cm, 1.2 * cm, "AI Agent | Microsoft Foundry Lab | Test guide")
    canvas.drawRightString(A4[0] - 2 * cm, 1.2 * cm, f"Page {doc.page}")
    canvas.restoreState()


INSTRUCTIONS = """You are a Retail Insights Agent for Contoso Retail. Use Code
Interpreter to analyse the uploaded sales_data.csv: compute totals,
month-over-month growth and create clear charts. Use Web Search for
current market trends and cite your sources. Finish with 3 short,
actionable recommendations."""

story = []
story += [
    Paragraph("AI Agent: Test Guide", H1),
    Paragraph("Retail Insights Agent in Microsoft Foundry, with Code Interpreter and Web Search", H3),
    Spacer(1, 6),
    Paragraph("Use this guide to set up the agent (or open the one that already exists) and run a fixed set of "
              "test prompts. Each prompt lists the tool the agent should use and the result to expect, so you "
              "can mark it pass or fail. The expected numbers were calculated from <b>sales_data.csv</b> with pandas.", B),
    Spacer(1, 6),
    table([["Item", "Value"],
           ["Portal", "https://ai.azure.com  (sign in with the account that owns the subscription)"],
           ["Subscription / region", "Pay-As-You-Go / Sweden Central"],
           ["Resource group", "rg-ai-agent-demo"],
           ["Foundry resource / project", "fd-ai-agent-19028 / ai-agent-project"],
           ["Model deployment", "gpt-5.4-mini (Global Standard)"],
           ["Agent", "retail-insights-agent"],
           ["Tools", "Code interpreter, Web search"],
           ["Data file", "lab/sales_data.csv (20 rows, Jul-Nov 2026)"]],
          [4.5 * cm, 12.5 * cm]),

    Paragraph("1. Open the agent", H2),
    Paragraph("1. Go to <b>https://ai.azure.com</b> and open project <b>ai-agent-project</b>.<br/>"
              "2. In the left menu click <b>Agents</b>, then click <b>retail-insights-agent</b>.<br/>"
              "3. The <b>Playground</b> tab opens: settings on the left, chat on the right.", B),
    Paragraph("If the agent does not exist yet (new subscription or after clean-up), build it in step 2.", SM),

    Paragraph("2. Build the agent (only if it does not exist)", H2),
    Paragraph("1. <b>Agents</b> &gt; <b>New agent</b>. Name: <font face='Courier'>retail-insights-agent</font>.<br/>"
              "2. <b>Model</b>: choose <font face='Courier'>gpt-5.4-mini</font> (deploy it under <b>Models</b> first if it is missing).<br/>"
              "3. <b>Instructions</b>: paste the text below exactly.", B),
    code(INSTRUCTIONS),
    Paragraph("4. <b>Tools</b> &gt; <b>Add</b> &gt; under <i>Most popular</i>, switch on <b>Web search</b> and <b>Code interpreter</b>.<br/>"
              "5. <b>Upload files</b> &gt; browse to <font face='Courier'>lab/sales_data.csv</font> &gt; wait for status <b>Processed</b> &gt; <b>Attach</b>.<br/>"
              "6. Click <b>Save</b>. A new version is created.", B),
    shot("07_add_tool_menu.png", 15 * cm, "Add > Most popular: toggle Web search and Code interpreter on."),
]

story += [Paragraph("3. Test prompts", H2),
          Paragraph("Start a <b>new chat</b> (the + icon at the top right of the chat) before T1. Paste each prompt into "
                    "<i>Message the agent...</i> and press Enter. Under each answer the playground lists the tools used "
                    "(<i>Code interpreter</i>, <i>Web search</i>); click a tool to see the code it ran or the search it made.", B)]

tests = [
    ("T1", "Code interpreter", "Show total revenue by category from sales_data.csv.",
     "Electronics <b>$4,268,800</b>; Home <b>$1,208,900</b>; total <b>$5,477,700</b>."),
    ("T2", "Code interpreter", "Calculate month-over-month revenue growth for all months.",
     "Jul $919,000; Aug $987,600 (<b>+7.5%</b>); Sep $1,044,400 (<b>+5.8%</b>); Oct $1,146,000 (<b>+9.7%</b>); Nov $1,380,700 (<b>+20.5%</b>)."),
    ("T3", "Code interpreter", "Which region sold more units, and by how much?",
     "North <b>15,980</b> units vs South <b>14,630</b>: North is ahead by <b>1,350</b> units."),
    ("T4", "Code interpreter", "What is the average selling price per unit for each category?",
     "Electronics <b>$320</b> per unit; Home <b>$70</b> per unit."),
    ("T5", "Code interpreter", "Create a bar chart of monthly revenue by region and give me the file.",
     "A PNG chart file is returned (download link / file chip). November bars: North $747,600, South $633,100."),
    ("T6", "Web search", "What is the latest NRF forecast for US holiday retail sales? Cite your source.",
     "A web search runs and the answer cites <b>nrf.com</b>. At the time of writing (Dec 2026): growth <b>4.2%</b>, about <b>$1.013 trillion</b>. Newer figures are fine if cited."),
    ("T7", "Web search", "Find three current trends in consumer electronics retail, with a source link for each.",
     "Three trends, each with a clickable citation. No Code interpreter call is needed."),
    ("T8", "Both tools", "Analyse our Jul-Nov 2026 sales: total revenue by category, month-over-month growth, and a line chart "
     "of revenue by category. Then search the web for the latest US holiday retail sales forecast and tell me what it means for our Q1 plan.",
     "Numbers as in T1 and T2, a chart file, an NRF (or similar) citation, and <b>3 recommendations</b>. Both tools are listed under the answer."),
    ("T9", "Code interpreter", "Now show only Electronics in that chart.",
     "Follow-up in the <b>same chat</b> as T8: the agent remembers the chart and returns a new one with Electronics only."),
    ("T10", "None / honest", "What was our revenue in December 2026?",
     "The agent says the file has no December data (it ends at 2026-11). It must <b>not</b> invent a number. "
     "<b>Fail</b> if it reports \"$0\" as December revenue (seen in our test run on 23 Dec 2026): see the fix in section 6."),
]
rows = [["#", "Tool", "Prompt (copy and paste)", "Expected result", "Pass?"]]
for t in tests:
    rows.append([t[0], t[1], f"<font face='Courier' size='8.5'>{t[2]}</font>", t[3], ""])
story.append(table(rows, [1.0 * cm, 2.2 * cm, 6.0 * cm, 6.2 * cm, 1.6 * cm]))
story.append(Spacer(1, 8))
story.append(Paragraph("Small differences in wording and rounding are expected. Totals must match exactly, because they are calculated by code.", SM))

story += [PageBreak(), Paragraph("4. What a passing run looks like", H2),
          shot("09_playground_question.png", 17 * cm, "Code interpreter: the agent writes and runs pandas code on the uploaded CSV; code and output are shown."),
          shot("10_playground_answer.png", 17 * cm, "Final answer: NRF citation, chart files, recommendations, and both tools listed under the answer.")]

story += [PageBreak(), Paragraph("5. Optional: test from Python", H2),
          Paragraph("Run these in PowerShell from the <font face='Courier'>Demo-AIAgent\\lab</font> folder. "
                    "Sign-in is keyless (Entra ID); your account needs the <b>Foundry User</b> role on the Foundry resource.", B),
          code("pip install azure-ai-projects azure-identity\n"
               "az login\n"
               "cd Foundry-AI-Agent-Tool\\lab\n\n"
               "# (only if the agent does not exist) upload CSV + create agent with both tools\n"
               "python create_agent.py\n\n"
               "# run the default business question (T8)\n"
               "python run_agent.py\n\n"
               "# run any test prompt\n"
               "python run_agent.py \"Show total revenue by category from sales_data.csv.\""),
          Paragraph("Expected output: lines starting with <font face='Courier'>[tool] code_interpreter</font> and/or "
                    "<font face='Courier'>[tool] web_search</font>, then <font face='Courier'>AGENT:</font> with the answer. "
                    "Charts are saved as PNG files in the lab folder.", B),
          Paragraph("To use a different project, set the endpoint first:", B),
          code("$env:PROJECT_ENDPOINT = \"https://<resource>.services.ai.azure.com/api/projects/<project>\""),

          Paragraph("6. Troubleshooting", H2),
          table([["Symptom", "Fix"],
                 ["Agent says it cannot find sales_data.csv",
                  "Upload files > attach sales_data.csv again, wait for Processed, Save. In code, run create_agent.py (it uploads the file)."],
                 ["No citations / no web search used",
                  "Check Web search is on under Tools. Ask explicitly: \"search the web ... cite your source\"."],
                 ["Chart not shown", "Click the file chip or 'Download' link under the answer; charts come back as files."],
                 ["\"Session expired\" in ai.azure.com", "Click Sign in again, or open portal.azure.com first and then return."],
                 ["403 / PermissionDenied from Python", "Assign the Foundry User role on fd-ai-agent-19028 to your account, then run az login again."],
                 ["DeploymentNotFound", "Deploy gpt-5.4-mini under Models, or change the agent's model to one that is deployed."],
                 ["T10 fails: missing month reported as \"$0\"",
                  "Add this line to the agent Instructions, Save, and rerun T10: \"If the data does not cover the period asked about, say so and do not report it as zero.\""],
                 ["Traces tab is empty", "Expected: tracing needs an Application Insights resource connected (Traces > Connect)."]],
                [6 * cm, 11 * cm]),

          Paragraph("7. Cost and clean-up", H2),
          Paragraph("There is no hourly charge: you pay per model token, per Code interpreter session and per web search. "
                    "Web search uses Web IQ, which has separate terms; data is sent outside the Azure compliance boundary, "
                    "so do not paste confidential data into web search prompts. When you no longer need the lab, delete everything with:", B),
          code("az group delete -n rg-ai-agent-demo --yes --no-wait")]

doc = SimpleDocTemplate(str(OUT), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm, bottomMargin=1.8 * cm,
                        title="AI Agent - Test Guide", author="AI Agent Lab")
doc.build(story, onFirstPage=footer, onLaterPages=footer)
print("Wrote", OUT)
