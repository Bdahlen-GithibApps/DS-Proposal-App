# AI integration for your NiceGUI proposal generator

**Azure OpenAI Service is your best integration path — it's separate from your M365 Copilot license but easy to add through Kimley-Horn's existing Microsoft Enterprise Agreement, costs under $15/month at your usage level, and has a mature Python SDK that works natively with NiceGUI's async architecture.** The most impactful AI features to build first are scope description generation, intelligent hour suggestions, and missing-service alerts — all button-triggered with human-in-the-loop controls. Microsoft 365 Copilot APIs do now exist but remain in preview and are less suited for custom app integration than direct Azure OpenAI access.

---

## M365 Copilot APIs exist but aren't your best option

Microsoft launched M365 Copilot APIs at Build 2025, exposing programmatic access through the Graph API namespace at `graph.microsoft.com/beta/copilot/`. A Python SDK is available (`pip install microsoft-agents-m365copilot-beta`). However, **the Chat API — the most relevant endpoint for your use case — was in private preview** as of Build 2025 and has been rolling out to broader preview through late 2025 into 2026.

The critical distinction: **M365 Copilot and Azure OpenAI Service are completely separate products with separate licensing.** Your existing M365 Copilot licenses ($30/user/month) give you the embedded AI in Word, Excel, and Teams plus access to these new preview APIs — but they do not grant Azure OpenAI API access. Conversely, Azure OpenAI is consumption-based and gives you direct model access (GPT-4o, GPT-4.1, GPT-5) for custom applications.

The M365 Copilot APIs have significant limitations for your use case: they require delegated authentication (a user must be signed in via Entra ID — no background/daemon access), return text-only responses, don't support long-running tasks, and every user needs the $30/month Copilot license. More importantly, you can't control which model runs, can't customize system prompts fully, and can't get structured JSON output — all things you'll want for a proposal generator. The APIs are designed for conversational AI grounded in your org's M365 data (emails, SharePoint, Teams), which is valuable but different from what your app needs.

**The one useful M365 Copilot API is the Retrieval API** (public preview), which can pull relevant document extracts from SharePoint using natural language queries. If Kimley-Horn stores past proposals or scope templates in SharePoint, this could feed historical context into your AI pipeline. But for the core generation work, Azure OpenAI is the right tool.

---

## Azure OpenAI is the clear winner for your stack

At Kimley-Horn's expected usage of **50–100 proposals per month** with 2–3 API calls each, total API costs are remarkably low across all providers. The decision should be driven by security, integration ease, and your existing Microsoft relationship — not cost.

| Provider / Model | Monthly estimate | Annual | Key advantage |
|---|---|---|---|
| Azure OpenAI GPT-4.1-mini | ~$2 | ~$24 | Best value, good for structured tasks |
| Azure OpenAI GPT-4.1 | ~$10 | ~$117 | Excellent quality, 1M context window |
| Azure OpenAI GPT-4o | ~$12 | ~$146 | Proven workhorse, multimodal |
| OpenAI Direct GPT-4o | ~$12 | ~$146 | Same models, separate vendor |
| Claude Sonnet 4.5 | ~$17 | ~$203 | Best long-form writing quality |
| Ollama (self-hosted) | $0 API | Hardware | Full data control, lower quality |

**Azure OpenAI wins on five fronts for Kimley-Horn.** First, your existing Enterprise Agreement means procurement is streamlined — Azure OpenAI is billed as Azure consumption and can draw from pre-paid Azure credits (MACC). Second, data stays within your Azure tenant with a contractual no-training guarantee, covered by **SOC 2, ISO 27001, HIPAA, and FedRAMP** compliance. Third, it integrates with your existing Entra ID (Azure AD) for single sign-on and RBAC. Fourth, you get Virtual Network and Private Endpoint options to isolate API traffic. Fifth, the same `openai` Python package works for both Azure OpenAI and direct OpenAI — switching providers later requires changing two lines of code.

The Python integration is straightforward:

```python
from openai import AzureOpenAI

client = AzureOpenAI(
    azure_endpoint="https://YOUR-RESOURCE.openai.azure.com/",
    api_key=os.environ["AZURE_OPENAI_KEY"],
    api_version="2024-12-01-preview"
)
```

One strategic note: Claude Sonnet 4.5 from Anthropic is widely regarded as producing superior long-form structured writing — relevant for proposal narratives. Claude is now available through Azure's model catalog (Azure Foundry), so you could access both GPT and Claude models under one Azure billing umbrella. A practical pattern would be **GPT-4.1-mini for structured tasks** (hour suggestions, completeness checks) and **Claude Sonnet for narrative generation** (scope descriptions, executive summaries).

---

## How NiceGUI's async architecture handles AI calls

NiceGUI is built on FastAPI/Starlette (ASGI) with a Vue/Quasar frontend connected via WebSocket. Every event handler can be async, and NiceGUI automatically manages the background execution context. This makes LLM integration natural — you don't need to fight the framework.

**For streaming responses** (the preferred pattern for text generation), use the native async OpenAI client with `async for`:

```python
from nicegui import ui
from openai import AsyncAzureOpenAI

client = AsyncAzureOpenAI(...)

async def generate_scope():
    generate_btn.disable()
    with output_container:
        content = ui.html('Generating...')
    
    full_text = ''
    response = await client.chat.completions.create(
        model='gpt-4o', stream=True,
        messages=[{'role': 'system', 'content': system_prompt},
                  {'role': 'user', 'content': build_scope_prompt()}]
    )
    async for chunk in response:
        if chunk.choices[0].delta.content:
            full_text += chunk.choices[0].delta.content
            content.set_content(full_text)
    
    generate_btn.enable()
    ui.notify('Scope generated!', type='positive')
```

The key NiceGUI patterns for AI features are:

- **`run.io_bound(callback, *args)`** wraps synchronous API calls in a thread pool — use this when a library doesn't support async natively
- **`ui.spinner('dots', size='lg')`** with `.visible` toggling provides loading states
- **`ui.html()` with `set_content()`** updates streaming text in-place without rebuilding the component tree (do not use `@ui.refreshable` for streaming — it's unnecessary overhead)
- **`ui.download(bytes, filename)`** triggers in-memory file downloads, integrating directly with your python-docx generation
- **`app.storage.user`** provides per-session persistent storage for conversation history or AI suggestions

A critical pitfall: **never call `ui.notify` from within `run.io_bound` threads** — it throws an empty slot stack error. Always await the result in the async handler first, then notify. Similarly, when creating UI elements from background tasks, wrap them in `with container:` to establish the correct slot context.

For your python-docx integration, AI-generated content flows naturally into document creation:

```python
async def generate_and_download():
    ai_content = await generate_ai_sections()  # returns dict
    doc = Document('template.docx')
    doc.add_heading('Executive Summary', level=1)
    doc.add_paragraph(ai_content['summary'])
    # ... build remaining sections ...
    buffer = BytesIO()
    doc.save(buffer)
    ui.download(buffer.getvalue(), 'proposal.docx')
```

For API key management, use `.env` files with `python-dotenv` in development and environment variables in production. NiceGUI's own documentation recommends this pattern. For enterprise deployment at Kimley-Horn, Azure Key Vault accessed at startup is the most secure option.

---

## The highest-value AI features to build first

Based on what leading AEC proposal tools (Joist AI, AutogenAI, Civils.ai) offer and what maps to your three-tab architecture, here are features prioritized by impact and implementation difficulty.

**Priority 1 — quick wins that transform the workflow:**

Scope description generation is the single highest-impact feature. A "✨ Generate Scope" button next to each selected service takes the property parameters (acreage, zoning, jurisdiction) plus the service type and produces a detailed scope paragraph. This replaces the most tedious part of proposal writing — drafting boilerplate scope language customized to each project. Implementation is straightforward: a system prompt containing your firm's standard scope templates plus a user prompt with the structured project data. Assumptions and exclusions auto-generation works identically — selected services map to standard assumptions that the LLM assembles and contextualizes.

**Priority 2 — core AI value requiring historical data:**

Intelligent hour suggestions are the feature with the highest long-term ROI. Feed the AI property parameters plus historical proposal data (hours proposed for similar projects) and get per-service hour recommendations. This requires building a small database or CSV of past proposals — even 50–100 historical data points dramatically improve suggestions. Display suggestions inline next to each service's hour input with **accept/edit/reject controls** and confidence indicators ("Based on 8 similar projects in Wake County"). Missing-service alerts run as ambient checks: when a user selects services for a commercial site development but omits traffic impact analysis, a yellow indicator appears noting this service was included in **87% of similar projects**.

**Priority 3 — document generation enhancements:**

An executive summary generator synthesizes all structured data (property details, selected services, total fee, timeline) into a polished 2–3 paragraph narrative. A cover letter drafter adjusts tone based on client type (municipal vs. private developer). These plug directly into your existing python-docx pipeline — AI generates the text, your template engine handles formatting and branding.

---

## Designing the AI interaction model across three tabs

**Tab 1 (Property Info)** should use background AI processing. When property data loads, trigger a background task that generates a 2–3 sentence property summary and pre-computes service recommendations. By the time the user navigates to Tab 2, suggestions are ready. Add ambient risk/complexity flags — flood zone proximity, wetland adjacency, steep topography — as colored badges that appear automatically after property lookup completes.

**Tab 2 (Service Selection)** is where most AI interaction lives, and it should be **button-triggered with inline results**. Place sparkle-icon buttons next to individual services ("✨ Suggest Hours") and a batch button at the top ("✨ Suggest All Hours"). Scope descriptions generate per-service via button click, appearing in an editable text area directly below the service row. Missing-service alerts should be ambient — a non-intrusive yellow banner that updates as the user adds or removes services. The key UX principle from enterprise AI research: **AI suggests, human decides.** Show before/after values, let users accept or edit each suggestion individually, and clearly mark AI-generated content with a visual indicator.

**Tab 3 (Document Generation)** should offer button-triggered generation for narrative sections (executive summary, cover letter, methodology) with a preview pane showing the generated text before it's inserted into the DOCX. The workflow: user clicks "✨ Generate Executive Summary" → AI streams the text into a preview area → user edits if needed → clicks "Insert into Proposal" → text flows into the python-docx template → final "Download DOCX" button produces the file.

**What data to pass as AI context:** Every AI call should receive the property details (size, zoning, jurisdiction, flood zone), all selected services with parameters, the project type classification, and the client type. For hour suggestions and completeness checking, include historical proposal data via RAG — store past proposals in a simple vector database (ChromaDB works well for small datasets) or even a structured CSV that gets included in the prompt context. For scope generation, include your firm's standard scope language templates as part of the system prompt. Keep prompts under **4,000 tokens of context** for most calls to maintain quality and speed.

---

## Recommended implementation roadmap

**Week 1–2: Foundation.** Set up Azure OpenAI resource through Kimley-Horn's Azure tenant (requires IT to provision the resource and assign RBAC). Create a service layer in your NiceGUI app — a single `ai_service.py` module that wraps the OpenAI client with your system prompts, handles errors, and provides typed responses. Use `.env` for API keys. Test basic prompt-response flow.

**Week 3–4: First feature — scope description generator.** Build the "✨ Generate Scope" button on Tab 2. Write system prompts containing Kimley-Horn's standard scope templates for each service category. Wire streaming responses into editable `ui.textarea` elements. Add loading spinners and error handling. This single feature will demonstrate value and build trust with users.

**Week 5–6: Hour suggestions and completeness checks.** Compile historical proposal data (even a spreadsheet export works). Build prompts that include relevant historical context alongside current project parameters. Add confidence indicators and accept/edit controls to the UI.

**Week 7–8: Document generation AI.** Add executive summary and cover letter generation to Tab 3. Integrate AI-generated text into your existing python-docx pipeline with a preview-then-insert workflow.

**Ongoing: Feedback loop.** Track which AI suggestions users accept vs. edit vs. reject. This data improves prompts over time and eventually supports fine-tuning or few-shot learning. The firms getting the most value from AI proposal tools are those that **continuously feed completed project data back into their models** — actual hours vs. estimated hours is the most valuable signal for improving future suggestions.

---

## Conclusion

The practical path forward is Azure OpenAI Service, not M365 Copilot. Your existing Microsoft relationship makes Azure OpenAI the lowest-friction option with the strongest security posture — and at under $15/month in API costs, the economics are trivial. NiceGUI's async-first architecture handles LLM integration elegantly through native `async for` streaming, `run.io_bound()` for blocking calls, and `ui.download()` for document delivery. Start with scope description generation as your first feature — it's the highest-impact, lowest-complexity win that will prove the concept to your team. The M365 Copilot APIs are worth monitoring (especially the Retrieval API for pulling from SharePoint), but they're still maturing and aren't the right foundation for a custom proposal tool today.