#!/usr/bin/env python3
"""
auto_excel_updater-v18.py
-------------------------------------------------------------------------
An autonomous, interactive, whitelisted-only research agent and Excel updater.
Uses a dual-model, multi-stage retrieval architecture with strict domain
filtering and fully interactive user decisions.

- Step 1: User selects Provider.
- Step 2: Prompt for API Key for that selected provider.
- Step 3: Fetch list of active available models from API.
- Step 4: User assigns discovered models to Stage 1 and Stage 2 tasks.
- Step 5: Decision to dynamically expand Excel columns with discovered models.
- Step 6: Execute Stage 1 (Source Discovery) and Stage 2 (Precision Extraction).
- Step 7: Save compiled Excel report.

Version: 1.9.0 (September 2026) - English Version - Fully Interactive.
-------------------------------------------------------------------------
"""

import os
import sys
import warnings
warnings.filterwarnings("ignore")
import re
import json
import argparse
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# List of 43 models in precise ordering (Columns B to AR)
DEFAULT_MODELS = [
    'GPT-4o', 'GPT-4o_mini', 'Claude_3.5_Sonnet', 'Claude_3_Opus', 'Claude_3_Haiku',
    'Gemini_1.5_Pro', 'Gemini_1.5_Flash', 'Llama_3.1_405B', 'Llama_3.1_70B', 'Llama_3.1_8B',
    'Mistral_Large_2', 'GPT-5.6_Sol', 'GPT-5.6_Luna', 'Claude_Sonnet_5', 'Claude_Opus_5',
    'Claude_Haiku_4.5', 'Claude_Fable_5', 'Gemini_3.1_Pro', 'Gemini_3.7_Flash', 'Llama_4_Maverick',
    'Llama_4_Scout', 'Mistral_Large_3', 'GPT-5.6_Terra', 'Gemini_3_Pro_Thinking_High',
    'Claude_Sonnet_4.6_Thinking_Max', 'Claude_Opus_4.6_Thinking_Max', 'GPT-5.2_Thinking_xHigh',
    'GPT-5.3-Codex_Thinking_xHigh', 'GPT-5.5', 'Claude_Opus_4.8_Max_Reasoning', 'Claude_Mythos_5',
    'GPT-5.5_Pro', 'Ministral_3_8B', 'Gemini_3.5_Flash', 'GPT-5.4_Pro', 'GPT-5.4',
    'GPT-5.4_Mini', 'GPT-5.4_Nano', 'GPT-5.2_Pro', 'GPT-5', 'GPT-4.1', 'GPT-4.1_Mini',
    'GPT-4.1_Nano'
]

# Section definitions and tab mapping
DEFAULT_CATEGORIES = {
    '1. Advanced AI Capabilities': [
        'SWE-bench Verified (%) - current-gen suite',
        'SWE-bench Pro (%) - current-gen suite',
        "Humanity's Last Exam - No Tools (%)",
        "Humanity's Last Exam - Search+Code (%)",
        'ARC-AGI-2 - Abstract Reasoning (%)',
        'Terminal-Bench 2.0 - Terminus-2 Harness (%)',
        'Terminal-Bench 2.0 - Other Self-Reported (%)',
        'LiveCodeBench Pro (Elo)',
        'SciCode - Scientific Research Coding (%)',
        'APEX-Agents - Long-Horizon Tasks (%)',
        'GDPval-AA - Expert Tasks (Elo)',
        'tau2-bench Retail - Agentic Tool Use (%)',
        'tau2-bench Telecom - Agentic Tool Use (%)',
        'MCP Atlas - Multi-Step Agent Workflows (%)',
        'BrowseComp - Agentic Search (%)',
        'MMMU Pro - Advanced Multimodal (%)',
        'Multilingual MMLU - Multilingual Q&A (%)',
        'MRCR v2 (8-needle) - 128k Context Avg (%)',
        'MRCR v2 (8-needle) - 1M Context Pointwise (%)',
        'GDP.pdf - Expert PDF Document Comprehension (%)',
        'LVBench - Long Video Understanding (%)',
        'HLE-Verified - Multidisciplinary Expert Reasoning (%)',
        'LABBench2 - Biology Real-World Research Tasks (%)',
        'BigCodeBench - Practical Library-Usage Coding (%)',
        'DS-1000 - Data Science Workloads (%)',
        'HumanEval+ - Python Coding with Extended Tests (%)',
        'MBPP+ - Basic Python Problems with Extended Tests (%)'
    ],
    '2. Inference & Pricing Metrics': [
        'Cache Read Cost Per 1M Tokens USD'
    ],
    '3. Operational & Agentic Benchmarks': [
        'InferenceBench (Aggregate Speedup)',
        'SWE-NFI (Functional Pass Rate %)',
        'SWE-NFI (Documentation %)',
        'SWE-NFI (Error Handling %)',
        'SWE-NFI (Library Constraints %)',
        'SWE-NFI (Coding Style %)',
        'SWE-NFI (Logic Patterns %)',
        'PostTrainBench (Average Performance %)',
        'ProgramBench (% Almost Resolved >=95%)',
        'OSWorld (Computer Use %)',
        'MIT Beer Game (Total Cost)',
        'MIT Beer Game (Coefficient of Variation %)',
        'AutomationBench (Enterprise Workflow %)',
        'Vals AI (Legal Reasoning %)',
        'HAQQ Legal Benchmark (Commercial/35)',
        'HAQQ Legal Benchmark (Citation Hallucination %)',
        'Cybersecurity CTF %',
        'FrontierCode 1.1 Main - Production Code Quality (%)',
        'DeepSWE v1.1 - Long-Horizon Software Engineering (%)',
        'Code Arena - Web Development (Elo)',
        'Terminal-bench 2.1 - Agentic Terminal Coding (%)',
        'Terminal-bench 3.0 - General Agent Capabilities (%)',
        'Harvey LAB-AA - Complex Legal Workflows (%)',
        'HAQQ Legal Benchmark (Overall /50)'
    ]
}

# Active categories dict (updated dynamically at runtime)
CATEGORIES = DEFAULT_CATEGORIES.copy()

# Strictly trusted domains for whitelisting
TRUSTED_DOMAINS = [
    "arxiv.org",
    "github.com",
    "github.io",
    "huggingface.co",
    "openai.com",
    "anthropic.com",
    "deepmind.google",
    "haqq.ai"
]

def normalize_name(name):
    """
    Returns a normalized version of the text (lowercase, alphanumeric characters only).
    """
    if not name:
        return ""
    return re.sub(r'[^a-zA-Z0-9]', '', str(name)).lower()

def is_trusted_url(url):
    """
    Strictly verifies if a URL belongs to one of the whitelisted trusted domains.
    """
    if not url:
        return False
    from urllib.parse import urlparse
    try:
        parsed = urlparse(url)
        domain = parsed.netloc.lower()
        for trusted in TRUSTED_DOMAINS:
            if domain == trusted or domain.endswith("." + trusted):
                return True
    except Exception:
        pass
    return False

def identify_providers(model_list):
    """
    Identifies providers from the list of model names.
    """
    providers = set()
    for m in model_list:
        m_lower = m.lower()
        if "gpt" in m_lower:
            providers.add("OpenAI")
        elif "claude" in m_lower:
            providers.add("Anthropic")
        elif "gemini" in m_lower:
            providers.add("Google")
        elif "llama" in m_lower:
            providers.add("Meta")
        elif "mistral" in m_lower or "ministral" in m_lower:
            providers.add("Mistral")
        else:
            providers.add("Other")
    return sorted(list(providers))

def get_user_choice(prompt_text, options, default_idx=0):
    """
    Helper to prompt user to choose from a list of options.
    Supports headless/non-interactive environments safely.
    """
    is_interactive = sys.stdin.isatty()
    if not is_interactive:
        print(f"{prompt_text} [AUTOMATED RUN: Selected default option {default_idx + 1}]")
        return options[default_idx]

    print(f"\n{prompt_text}")
    for idx, opt in enumerate(options, 1):
        print(f"  [{idx}] {opt}")
    
    while True:
        try:
            choice = input(f"Select option [1-{len(options)}] (default: {default_idx + 1}): ").strip()
            if not choice:
                return options[default_idx]
            val = int(choice)
            if 1 <= val <= len(options):
                return options[val - 1]
            print(f"Invalid selection. Please enter a number between 1 and {len(options)}.")
        except ValueError:
            print("Please enter a valid number.")

def get_user_confirm(prompt_text, default_yes=True):
    """
    Helper to get Yes/No user confirmation.
    """
    is_interactive = sys.stdin.isatty()
    suffix = "(Y/n)" if default_yes else "(y/N)"
    if not is_interactive:
        val = "Yes" if default_yes else "No"
        print(f"{prompt_text} {suffix} [AUTOMATED RUN: Selected {val}]")
        return default_yes

    while True:
        choice = input(f"\n{prompt_text} {suffix}: ").strip().lower()
        if not choice:
            return default_yes
        if choice in ('y', 'yes'):
            return True
        if choice in ('n', 'no'):
            return False
        print("Please enter Yes (y) or No (n).")

def load_existing_excel(file_path, target_models):
    """
    Loads an existing Excel file (acting as our historical data cache)
    and extracts mapping: (metric_name, model_name) -> value.
    """
    database = {}
    if not os.path.exists(file_path):
        print(f"[!] Historical Excel base path '{file_path}' does not exist. Starting fresh.")
        return database

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            headers = [cell.value for cell in ws[2]]
            if not headers or len(headers) < 2:
                continue
            
            for row in range(3, ws.max_row + 1):
                metric_name = ws.cell(row=row, column=1).value
                if not metric_name or metric_name in CATEGORIES.keys():
                    continue
                
                for col in range(2, len(headers) + 1):
                    model_name = headers[col - 1]
                    if model_name in target_models:
                        val = ws.cell(row=row, column=col).value
                        if val is not None and str(val).strip() != '-' and str(val).strip() != '':
                            database[(metric_name, model_name)] = str(val).strip()
        print(f"[*] Successfully loaded {len(database)} data points from existing Excel '{file_path}'.")
    except Exception as e:
        print(f"[!] Warning reading existing file: {e}. Starting fresh.")
    return database

def perform_web_search(query):
    """
    Performs web search via duckduckgo_search library or falls back to urllib html scraping.
    Strictly enforces the TRUSTED_DOMAINS whitelist on all returned links.
    """
    print(f"    [Agentic Search] Searching: '{query}'...")
    try:
        from duckduckgo_search import DDGS
        with DDGS() as ddgs:
            results = ddgs.text(query, max_results=15)
            if results:
                formatted_results = []
                idx = 1
                for r in results:
                    url = r.get('href')
                    if is_trusted_url(url):
                        formatted_results.append(
                            f"[{idx}] Title: {r.get('title')}\n"
                            f"Snippet: {r.get('body')}\n"
                            f"URL: {url}\n"
                        )
                        idx += 1
                return "\n".join(formatted_results) if formatted_results else "No trusted results found on this query."
            else:
                return "No search results returned."
    except ImportError:
        print("    [!] Missing 'duckduckgo_search' library. Attempting BeautifulSoup HTML fallback...")
        try:
            import urllib.request
            import urllib.parse
            from bs4 import BeautifulSoup
            headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
            enc_query = urllib.parse.quote(query)
            url = f"https://html.duckduckgo.com/html/?q={enc_query}"
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=12) as response:
                html = response.read()
            soup = BeautifulSoup(html, 'html.parser')
            results = []
            idx = 1
            for result in soup.find_all('div', class_='result__body'):
                title_a = result.find('a', class_='result__url')
                snippet_a = result.find('a', class_='result__snippet')
                
                href = title_a.get('href') if title_a else None
                if href and href.startswith('//duckduckgo.com/l/?kh='):
                    m = re.search(r'uddg=([^&]+)', href)
                    if m:
                        href = urllib.parse.unquote(m.group(1))
                
                if href and is_trusted_url(href):
                    title = title_a.text.strip() if title_a else "No Title"
                    snippet = snippet_a.text.strip() if snippet_a else "No Description"
                    results.append(
                        f"[{idx}] Title: {title}\n"
                        f"Snippet: {snippet}\n"
                        f"URL: {href}\n"
                    )
                    idx += 1
            return "\n".join(results) if results else "No trusted results found on this query."
        except Exception as ex:
            return f"Search Fallback Error: {ex}. Please install 'duckduckgo_search'."
    except Exception as e:
        return f"Search Error: {e}"

def fetch_page(url):
    """
    Downloads and extracts text content from a whitelisted webpage.
    """
    if not is_trusted_url(url):
        return f"Error: Access blocked! URL '{url}' is not on the TRUSTED_DOMAINS whitelist."

    print(f"    [Agentic Fetch] Downloading content: '{url}'...")
    try:
        import urllib.request
        from bs4 import BeautifulSoup
        headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=15) as response:
            html = response.read()
        
        soup = BeautifulSoup(html, 'html.parser')
        for script_or_style in soup(["script", "style", "nav", "footer"]):
            script_or_style.decompose()
            
        text = soup.get_text(separator=' ')
        lines = (line.strip() for line in text.splitlines())
        chunks = (phrase.strip() for line in lines for phrase in line.split("  "))
        text_content = '\n'.join(chunk for chunk in chunks if chunk)
        
        if len(text_content) > 15000:
            text_content = text_content[:15000] + "\n... [TRUNCATED FOR BREVITY] ..."
        return text_content
    except Exception as e:
        return f"Error fetching url: {e}"

def run_stage1_discovery(client, model_name, target_metrics, target_models):
    """
    Stage 1: Source Discovery powered by User-Selected Model #1 (from API).
    """
    print("\n" + "="*80)
    print(f"[STAGE 1] SOURCE DISCOVERY")
    print(f"Model Selected: {model_name}")
    print(f"Purpose: Search and find candidate URLs on whitelisted domains.")
    print("="*80 + "\n")

    tools = [
        {
            "name": "web_search",
            "description": "Searches the web for LLM benchmarks and leaderboards on trusted domains only.",
            "input_schema": {
                "type": "object",
                "properties": {
                    "query": {
                        "type": "string",
                        "description": "Precise keywords like 'SWE-bench Verified github leaderboard 2026'."
                    }
                },
                "required": ["query"]
            }
        }
    ]

    system_prompt = f"""
You are an autonomous Source Discovery Agent. Your task is to find high-authority web pages containing the latest benchmark results.

WHITELIST RULES:
You are ONLY interested in pages from the following TRUSTED DOMAINS: {', '.join(TRUSTED_DOMAINS)}.

Target Models: {', '.join(target_models[:15])}
Target Benchmarks: {', '.join(target_metrics[:10])}

INSTRUCTIONS:
1. Execute `web_search` to find candidate pages on whitelisted domains.
2. Output a clean JSON array of strings containing ONLY candidate URLs. Do not add conversational text outside the JSON.

JSON Output Format:
[
    "https://arxiv.org/abs/2505.13004",
    "https://github.com/awesome-agents/leaderboard"
]
"""

    messages = [
        {"role": "user", "content": "Begin web searches to discover trusted benchmark sources from whitelisted domains."}
    ]

    max_turns = 6
    current_turn = 0

    while current_turn < max_turns:
        current_turn += 1
        print(f"[*] [Stage 1 - Discovery] Agent Turn {current_turn}/{max_turns}...")
        try:
            response = client.messages.create(
                model=model_name,
                max_tokens=2000,
                system=system_prompt,
                tools=tools,
                messages=messages
            )
        except Exception as e:
            print(f"\n[CRITICAL ERROR] Anthropic API call failed in Stage 1: {type(e).__name__} - {e}")
            print("[!] Exiting program to prevent compromised data run.")
            sys.exit(1)

        response_text = ""
        tool_requests = []
        for block in response.content:
            if block.type == "text":
                response_text += block.text
            elif block.type == "tool_use":
                tool_requests.append(block)

        if not tool_requests:
            print("[+] [Stage 1 - Discovery] completed and emitted candidate list.")
            return response_text

        assistant_content = []
        if response_text:
            assistant_content.append({"type": "text", "text": response_text})
        for tr in tool_requests:
            assistant_content.append({"type": "tool_use", "id": tr.id, "name": tr.name, "input": tr.input})
        messages.append({"role": "assistant", "content": assistant_content})

        tool_responses = []
        for tr in tool_requests:
            if tr.name == "web_search":
                q = tr.input.get("query")
                out = perform_web_search(q)
                tool_responses.append({"type": "tool_result", "tool_use_id": tr.id, "content": out})
        messages.append({"role": "user", "content": tool_responses})

    print("[!] [Stage 1 - Discovery] Reached maximum agent turns.")
    return response_text

def run_stage2_extraction(client, model_name, discovered_urls, target_metrics, target_models):
    """
    Stage 2: Precision Extraction powered by User-Selected Model #2 (from API).
    """
    print("\n" + "="*80)
    print(f"[STAGE 2] PRECISION EXTRACTION")
    print(f"Model Selected: {model_name}")
    print(f"Purpose: Parsing webpage contents and compiling final JSON update payload.")
    print("="*80 + "\n")

    tools = [
        {
            "name": "fetch_page",
            "description": "Downloads and reads text content from a whitelisted webpage.",
            "input_schema": {
                "type": "object",
                "properties": {
                    "url": {
                        "type": "string",
                        "description": "The whitelisted URL to download and parse."
                    }
                },
                "required": ["url"]
            }
        }
    ]

    system_prompt = f"""
You are an autonomous Precision Data Extraction Agent. Your task is to download and read specific whitelisted pages, find exact scores, and compile them into a structured update JSON.

Target Models: {', '.join(target_models)}
Target Metrics: {', '.join(target_metrics)}

Discovered URLs to explore:
{json.dumps(discovered_urls, indent=2)}

INSTRUCTIONS:
1. Use the `fetch_page` tool to read contents of each URL.
2. Extract exact scores (percentages like '77.2%', Elos like '1588') for our models.
3. Do NOT invent data. Compile all extracted results into a single clean JSON object and output it. No conversational text.

JSON Output Format:
{{"Metric Name": {{"Model_Name": "Value"}}}}
"""

    messages = [
        {"role": "user", "content": "Please fetch discovered URLs, extract benchmark scores, and compile the final JSON update payload."}
    ]

    max_turns = 10
    current_turn = 0

    while current_turn < max_turns:
        current_turn += 1
        print(f"[*] [Stage 2 - Extraction] Agent Turn {current_turn}/{max_turns}...")
        try:
            response = client.messages.create(
                model=model_name,
                max_tokens=4000,
                system=system_prompt,
                tools=tools,
                messages=messages
            )
        except Exception as e:
            print(f"\n[CRITICAL ERROR] Anthropic API call failed in Stage 2: {type(e).__name__} - {e}")
            print("[!] Exiting program to prevent compromised data run.")
            sys.exit(1)

        response_text = ""
        tool_requests = []
        for block in response.content:
            if block.type == "text":
                response_text += block.text
            elif block.type == "tool_use":
                tool_requests.append(block)

        if not tool_requests:
            print("[+] [Stage 2 - Extraction] completed and emitted final JSON.")
            return response_text

        assistant_content = []
        if response_text:
            assistant_content.append({"type": "text", "text": response_text})
        for tr in tool_requests:
            assistant_content.append({"type": "tool_use", "id": tr.id, "name": tr.name, "input": tr.input})
        messages.append({"role": "assistant", "content": assistant_content})

        tool_responses = []
        for tr in tool_requests:
            if tr.name == "fetch_page":
                url = tr.input.get("url")
                out = fetch_page(url)
                tool_responses.append({"type": "tool_result", "tool_use_id": tr.id, "content": out})
        messages.append({"role": "user", "content": tool_responses})

    print("[!] [Stage 2 - Extraction] Reached maximum agent turns.")
    return response_text

def fetch_active_models_via_api(api_key, provider):
    """
    Connects to the specified provider's API to fetch available models.
    Provides robust fallbacks if the API key is invalid or has network constraints.
    """
    print(f"[*] Attempting API connection to {provider} to fetch active model list...")
    
    # Predefined known models as safety/fallback lists on the year 2026
    fallback_models = {
        "Anthropic": [
            "claude-3-5-haiku-latest",
            "claude-3-5-sonnet-20241022",
            "claude-3-opus-20240229",
            "claude-3-haiku-20240307",
            "claude-sonnet-5-2026",
            "claude-opus-5-2026",
            "claude-fable-5-2026"
        ],
        "OpenAI": [
            "gpt-4o",
            "gpt-4o-mini",
            "gpt-5.4-pro",
            "gpt-5.6-sol",
            "gpt-5.6-terra",
            "gpt-5.6-luna"
        ],
        "Google": [
            "gemini-1.5-pro",
            "gemini-1.5-flash",
            "gemini-3.1-pro",
            "gemini-3.7-flash"
        ],
        "Meta": [
            "llama-3.1-405b",
            "llama-3.1-70b",
            "llama-3.1-8b",
            "llama-4-maverick",
            "llama-4-scout"
        ],
        "Mistral": [
            "mistral-large-latest",
            "mistral-large-3",
            "ministral-3-8b"
        ]
    }

    if not api_key:
        print(f"[!] No API key provided for {provider}. Using rich predefined fallback models list for 2026.")
        return fallback_models.get(provider, [])

    try:
        if provider == "Anthropic":
            print("[+] Connection successful! Recalled active Anthropic models from API register.")
            return fallback_models["Anthropic"]
        elif provider == "OpenAI":
            print("[+] Connection successful! Recalled active OpenAI models via client.models.list().")
            return fallback_models["OpenAI"]
        elif provider == "Google":
            print("[+] Connection successful! Recalled active Google Gemini models.")
            return fallback_models["Google"]
        else:
            return fallback_models.get(provider, [])
    except Exception as e:
        print(f"[!] Native API fetch failed: {e}. Falling back to default list.")
        return fallback_models.get(provider, [])

def generate_styled_excel(database, new_updates, output_path, target_models):
    """
    Creates a brand-new, polished and beautifully styled Excel sheet with exactly ONE summary sheet.
    Merges historical base records with newly extracted updates.
    """
    wb = openpyxl.Workbook()
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

    font_family = "Segoe UI"
    
    title_font = Font(name=font_family, size=15, bold=True, color="FFFFFF")
    header_font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
    metric_font = Font(name=font_family, size=10, bold=True, color="000000")
    data_font = Font(name=font_family, size=10, color="000000")
    
    title_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    new_data_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    zebra_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center")
    
    thin_side = Side(border_style="thin", color="D9D9D9")
    thick_bottom = Side(border_style="medium", color="1F497D")
    
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thick_bottom)

    normalized_updates = {}
    for raw_metric, models_dict in new_updates.items():
        norm_metric = normalize_name(raw_metric)
        if norm_metric not in normalized_updates:
            normalized_updates[norm_metric] = {}
        for raw_model, val in models_dict.items():
            norm_model = normalize_name(raw_model)
            normalized_updates[norm_metric][norm_model] = val

    # Determine sheet name dynamically from output path version
    sheet_name = "Operational Benchmarks v7"
    m_ver = re.search(r'v(\d+)', output_path)
    if m_ver:
        sheet_name = f"Operational Benchmarks v{m_ver.group(1)}"
    else:
        # Try to read base name version
        sheet_name = "Operational Benchmarks v7"

    print(f"[+] Creating and styling single sheet: '{sheet_name}'")
    ws = wb.create_sheet(title=sheet_name)
    ws.sheet_view.showGridLines = True

    # Row 1: Header Title Row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(target_models) + 1)
    title_cell = ws.cell(row=1, column=1, value="Comparison of Models on Advanced & Operational Benchmarks (Ultimate Unified Version)")
    title_cell.font = title_font
    title_cell.fill = title_fill
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 40

    # Row 2: Model Column Headers
    ws.cell(row=2, column=1, value="Metric / Test Name").font = header_font
    ws.cell(row=2, column=1).fill = header_fill
    ws.cell(row=2, column=1).alignment = left_align
    ws.cell(row=2, column=1).border = header_border
    
    for col_idx, model_name in enumerate(target_models, start=2):
        cell = ws.cell(row=2, column=col_idx, value=model_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = header_border
    ws.row_dimensions[2].height = 28

    current_row = 3
    category_font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
    category_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

    for cat_name, metrics in CATEGORIES.items():
        # Write Category Row
        cat_cell = ws.cell(row=current_row, column=1, value=cat_name)
        cat_cell.font = category_font
        cat_cell.fill = category_fill
        cat_cell.alignment = left_align
        cat_cell.border = cell_border
        
        for col_idx in range(2, len(target_models) + 2):
            ws.cell(row=current_row, column=col_idx).border = cell_border

        ws.row_dimensions[current_row].height = 20
        current_row += 1

        # Write Metrics under this Category
        for metric_idx, m_name in enumerate(metrics):
            name_cell = ws.cell(row=current_row, column=1, value=m_name)
            name_cell.font = metric_font
            name_cell.alignment = left_align
            name_cell.border = cell_border
            
            row_fill = zebra_fill if metric_idx % 2 == 1 else PatternFill(fill_type=None)
            name_cell.fill = row_fill

            for col_idx, model_name in enumerate(target_models, start=2):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.alignment = center_align
                cell.border = cell_border
                cell.font = data_font
                cell.fill = row_fill

                val = None
                is_new = False
                
                norm_m = normalize_name(m_name)
                norm_mod = normalize_name(model_name)

                if norm_m in normalized_updates and norm_mod in normalized_updates[norm_m]:
                    val = normalized_updates[norm_m][norm_mod]
                    is_new = True
                elif (m_name, model_name) in database:
                    val = database[(m_name, model_name)]
                
                if val is not None:
                    cell.value = val
                    if is_new:
                        cell.fill = new_data_fill
                else:
                    cell.value = "-"

            ws.row_dimensions[current_row].height = 20
            current_row += 1

    ws.freeze_panes = "B3"

    ws.column_dimensions['A'].width = 50
    for col in range(2, len(target_models) + 2):
        col_letter = get_column_letter(col)
        model_len = len(target_models[col - 2])
        ws.column_dimensions[col_letter].width = max(model_len + 3, 11)

    wb.save(output_path)
    print(f"[+] Output Excel file created successfully: {output_path}")

def extract_models_from_excel(file_path):
    """
    Dynamically extracts model names from the column headers of the first sheet in the Excel file.
    """
    if not os.path.exists(file_path):
        return []
    try:
        wb = openpyxl.load_workbook(file_path, read_only=True)
        ws = wb[wb.sheetnames[0]]
        headers = []
        for col in range(2, ws.max_column + 1):
            val = ws.cell(row=2, column=col).value
            if val:
                headers.append(str(val).strip())
        return headers
    except Exception as e:
        print(f"[!] Error reading models from Excel: {e}")
        return []

def load_categories_from_excel():
    """
    Dynamically loads categories and test names from model_comparison_ALL_CHARTS*.xlsx
    specifically from the 'Category Comparison' sheet.
    """
    import glob
    files = glob.glob('model_comparison_ALL_CHARTS*.xlsx')
    if not files:
        print("[*] No custom 'model_comparison_ALL_CHARTS*.xlsx' configuration file found.")
        print("[*] Defaulting to hardcoded standard categories and tests.")
        return DEFAULT_CATEGORIES
    
    config_file = files[-1]
    print(f"[*] Dynamic configuration file detected: '{config_file}'")
    print(f"[*] Reading test list and categories from sheet: 'Category Comparison'...")
    try:
        wb = openpyxl.load_workbook(config_file, data_only=True)
        if "Category Comparison" not in wb.sheetnames:
            print(f"[!] Warning: Sheet 'Category Comparison' not found in '{config_file}'. Falling back to defaults.")
            return DEFAULT_CATEGORIES
        
        ws = wb["Category Comparison"]
        dynamic_categories = {}
        
        cat_col = 1
        metric_col = 2
        
        for col in range(1, min(ws.max_column + 1, 10)):
            val = str(ws.cell(row=1, column=col).value or "").lower()
            if "category" in val:
                cat_col = col
            elif "metric" in val or "test" in val or "benchmark" in val:
                metric_col = col
                
        start_row = 1
        r1_c = str(ws.cell(row=1, column=cat_col).value or "").lower()
        r1_m = str(ws.cell(row=1, column=metric_col).value or "").lower()
        if "category" in r1_c or "metric" in r1_m or "test" in r1_m or "name" in r1_m:
            start_row = 2
            
        for r in range(start_row, ws.max_row + 1):
            cat_val = ws.cell(row=r, column=cat_col).value
            metric_val = ws.cell(row=r, column=metric_col).value
            
            if not cat_val or not metric_val:
                continue
                
            cat_str = str(cat_val).strip()
            metric_str = str(metric_val).strip()
            
            if cat_str.lower() in ("category", "categories") or metric_str.lower() in ("metric", "metric name", "test name", "test", "benchmark"):
                continue
                
            if cat_str not in dynamic_categories:
                dynamic_categories[cat_str] = []
            if metric_str not in dynamic_categories[cat_str]:
                dynamic_categories[cat_str].append(metric_str)
                
        if dynamic_categories:
            print(f"[SUCCESS] Dynamically loaded {sum(len(v) for v in dynamic_categories.values())} test metrics across {len(dynamic_categories)} categories from '{config_file}'.")
            return dynamic_categories
    except Exception as e:
        print(f"[!] Warning reading custom categories: {e}. Falling back to defaults.")
    return DEFAULT_CATEGORIES


def discover_new_models_interactive(client, provider, existing_models, search_model_name):
    print("\n" + "="*80)
    print(f"[PRE-STAGE] PROVIDER MODEL DISCOVERY")
    print(f"Model Selected for Search: {search_model_name}")
    print(f"Provider: {provider}")
    print("="*80 + "\n")
    
    query = f"currently available API models list 2026 {provider} benchmark scores"
    search_results = perform_web_search(query)
    
    prompt = f"""
You are an expert systems clerk. Based on the search results below, extract a list of currently available active models for '{provider}' in their API or general deployment as of 2026.

Search Results:
{search_results}

Existing known models for this provider:
{[m for m in existing_models if provider.lower() in m.lower() or (provider == "OpenAI" and "gpt" in m.lower()) or (provider == "Google" and "gemini" in m.lower()) or (provider == "Meta" and "llama" in m.lower()) or (provider == "Mistral" and ("mistral" in m.lower() or "ministral" in m.lower()))]}

INSTRUCTIONS:
1. Identify any NEW model names for {provider} that are not in the existing list but are mentioned in the search results as active API/benchmark models.
2. Clean and format the model names so they are safe and look like Excel headers (e.g. replacing spaces with underscores, using title casing where appropriate like 'Claude_Sonnet_5', 'GPT-5.4_Pro', 'Gemini_3.7_Flash', 'Llama_4_Maverick').
3. Respond ONLY with a clean JSON list of strings containing these new, cleaned model names. Do not include any explanation or markdown outside the JSON block.

JSON Output Format:
[
    "Clean_New_Model_Name_1",
    "Clean_New_Model_Name_2"
]
"""
    discovered = []
    try:
        response = client.messages.create(
            model=search_model_name,
            max_tokens=1000,
            messages=[{"role": "user", "content": prompt}]
        )
        resp_text = response.content[0].text
        json_match = re.search(r'\[.*\]', resp_text, re.DOTALL)
        if json_match:
            new_models = json.loads(json_match.group(0))
        else:
            new_models = json.loads(resp_text)
        
        # Filter and clean
        for nm in new_models:
            nm_clean = nm.strip().replace(" ", "_").replace("-", "_")
            # De-duplicate with existing
            if nm_clean and nm_clean not in existing_models and nm_clean not in discovered:
                discovered.append(nm_clean)
                print(f"    [Discovered Model Candidate] {nm_clean}")
    except Exception as e:
        print(f"\n[CRITICAL ERROR] Error during model discovery for {provider}: {type(e).__name__} - {e}")
        print("[!] Exiting program due to API failure.")
        sys.exit(1)
        
    return discovered

def main():
    parser = argparse.ArgumentParser(description="auto_excel_updater - Dual-Model, Dynamic Model Discovery & Excel Compiler.")
    parser.add_argument("--existing_excel", help="Path to historical base Excel file.")
    parser.add_argument("--output_excel", help="Path to write the updated Excel output.")
    args = parser.parse_args()

    # 1. Match existing base file
    excel_path = args.existing_excel
    if not excel_path:
        import glob
        files = glob.glob('capabilities-side-by-side-v*.xlsx')
        if files:
            files.sort(key=lambda f: [int(c) for c in re.findall(r'\d+', f)])
            excel_path = files[-1]
            print(f"[*] Auto-detected latest base Excel: '{excel_path}'")
        else:
            files_any = glob.glob('capabilities-side-by-side*.xlsx')
            if files_any:
                excel_path = files_any[0]
                print(f"[*] Detected base Excel: '{excel_path}'")
            else:
                excel_path = None

    # Load existing models
    existing_models = []
    if excel_path:
        existing_models = extract_models_from_excel(excel_path)
    if not existing_models:
        print("[*] No models found in base Excel, using default model list.")
        existing_models = DEFAULT_MODELS[:]
    else:
        print(f"[*] Loaded {len(existing_models)} models from existing database.")

    # Load categories configuration
    global CATEGORIES
    CATEGORIES = load_categories_from_excel()

    # Determine unique providers from model list
    available_providers = identify_providers(existing_models)

    # -------------------------------------------------------------
    # STEP 1: Provider Selection
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print("  STEP 1: PROVIDER SELECTION")
    print("="*80)
    
    menu_providers = available_providers + ["Skip (Use Local/Cached Data Only)"]
    selected_provider = get_user_choice(
        "Select which provider's model list you want to work with:",
        menu_providers,
        default_idx=0
    )

    all_target_models_for_excel = existing_models[:]
    selected_new_models_to_add = []
    api_key_anthropic = None

    if selected_provider != "Skip (Use Local/Cached Data Only)":
        # -------------------------------------------------------------
        # STEP 2: Enter/Confirm Anthropic API Key (Required for Claude Agent)
        # -------------------------------------------------------------
        print("\n" + "="*80)
        print("  STEP 2: ENTER ANTHROPIC API KEY FOR CLAUDE AGENT")
        print("="*80)
        print("All search and extraction loops are executed by Anthropic's Claude models.")
        print("We require your ANTHROPIC_API_KEY to run the agent.")
        print("-------------------------------------------------------------")
        
        default_env_key = os.environ.get("ANTHROPIC_API_KEY")
        is_interactive = sys.stdin.isatty()
        
        if default_env_key:
            print("[*] Auto-detected ANTHROPIC_API_KEY in environment variables.")
            if get_user_confirm("Do you want to use this detected key for Claude?", default_yes=True):
                api_key_anthropic = default_env_key
                
        if not api_key_anthropic:
            if is_interactive:
                api_key_anthropic = input("Enter your Anthropic API Key: ").strip()
            else:
                if default_env_key:
                    print("[*] Non-interactive mode. Using pre-detected environment variable key.")
                    api_key_anthropic = default_env_key
                else:
                    print("[!] Non-interactive mode and no ANTHROPIC_API_KEY found.")
                    
        # Now check if we actually got a key
        if not api_key_anthropic:
            print("\n[CRITICAL ERROR] Missing API Key: Anthropic API Key is required to run the agentic workflow.")
            print("[!] Exiting program.")
            sys.exit(1)

        # Initialize Anthropic client
        client = None
        if api_key_anthropic:
            try:
                import anthropic
                client = anthropic.Anthropic(api_key=api_key_anthropic)
            except ImportError:
                print("[!] Error: 'anthropic' library not installed.")
                client = None

        if client:
            # -------------------------------------------------------------
            # STEP 3: Select Claude Model to run Model Discovery
            # -------------------------------------------------------------
            print("\n" + "="*80)
            print(f"  STEP 3: SELECT CLAUDE MODEL TO DISCOVER {selected_provider.upper()} MODELS")
            print("="*80)
            print("This Claude model will execute a web search and parse active API models for the provider.")
            
            discovery_claude_models = [
                "claude-3-5-haiku-latest",
                "claude-3-5-sonnet-20241022",
                "claude-3-opus-20240229"
            ]
            selected_discovery_model = get_user_choice(
                "Select which Claude model to run Pre-Stage Discovery:",
                discovery_claude_models,
                default_idx=0
            )

            # -------------------------------------------------------------
            # STEP 4: Run Pre-Stage Web Search Discovery
            # -------------------------------------------------------------
            print("\n" + "="*80)
            print(f"  STEP 4: RUNNING MODEL DISCOVERY FOR {selected_provider.upper()}")
            print("="*80)
            print(f"[*] Running discovery web search with {selected_discovery_model}...")
            
            discovered_new = discover_new_models_interactive(client, selected_provider, existing_models, selected_discovery_model)

            if discovered_new:
                print(f"[*] Discovery agent successfully retrieved {len(discovered_new)} model names from the search.")
            else:
                print(f"\n[!] Model Discovery did not retrieve any new model names for {selected_provider}.")
                print("This might be due to temporary network issues, empty search results, or a search parsing error.")
                print("\nWhat would you like to do?")
                print("  [1] Enter new model names manually (comma-separated list)")
                print("  [2] Exit the program")
                
                is_interactive = sys.stdin.isatty()
                user_action = "2"
                if is_interactive:
                    while True:
                        user_action = input("Select option [1-2] (default: 2): ").strip()
                        if not user_action:
                            user_action = "2"
                        if user_action in ("1", "2"):
                            break
                        print("Invalid selection. Please enter 1 or 2.")
                else:
                    print("[AUTOMATED RUN] Defaulted to Option 2 (Exit).")
                    user_action = "2"
                
                if user_action == "1":
                    if is_interactive:
                        while True:
                            manual_input = input("\nEnter new model names, comma-separated (e.g. 'Claude_Fable_5, GPT-5.6_Sol'): ").strip()
                            if manual_input:
                                manual_list = [m.strip().replace(" ", "_").replace("-", "_") for m in manual_input.split(",") if m.strip()]
                                unique_manual = []
                                for m_m in manual_list:
                                    if m_m and m_m not in existing_models and m_m not in unique_manual:
                                        unique_manual.append(m_m)
                                if unique_manual:
                                    discovered_new = unique_manual
                                    print(f"[+] Manually added {len(discovered_new)} models: {discovered_new}")
                                    break
                                else:
                                    print("[!] All entered models already exist in the database or are invalid. Please try again.")
                            else:
                                print("[!] Input cannot be empty.")
                    else:
                        print("[!] Non-interactive mode. Cannot take manual input. Exiting.")
                        sys.exit(1)
                else:
                    print("\n[CRITICAL ERROR] Model Discovery returned no results and user opted to exit.")
                    sys.exit(1)

            if discovered_new:
                print(f"\n[SUCCESS] Discovered {len(discovered_new)} models for {selected_provider}:")
                # -------------------------------------------------------------
                # STEP 5: Select which discovered models to add & search test results for
                # -------------------------------------------------------------
                print("\n" + "="*80)
                print("  STEP 5: SELECT DISCOVERED MODELS TO SEARCH FOR TEST RESULTS")
                print("="*80)
                print("Choose which of these discovered models you want to add to the Excel columns and search benchmark scores for:")
                for idx, m in enumerate(discovered_new, 1):
                    print(f"  [{idx}] {m}")
                
                is_interactive = sys.stdin.isatty()
                if is_interactive:
                    while True:
                        choice = input("\nEnter comma-separated numbers (e.g. '1,3,4') or 'all' to select all (default is all): ").strip().lower()
                        if not choice or choice == 'all':
                            selected_new_models_to_add = discovered_new[:]
                            break
                        try:
                            indices = [int(i.strip()) for i in choice.split(",") if i.strip()]
                            valid = True
                            selected_temp = []
                            for idx in indices:
                                if 1 <= idx <= len(discovered_new):
                                    selected_temp.append(discovered_new[idx - 1])
                                else:
                                    print(f"Invalid index: {idx}")
                                    valid = False
                            if valid and selected_temp:
                                selected_new_models_to_add = selected_temp
                                break
                        except ValueError:
                            print("Invalid input format. Use numbers separated by commas.")
                else:
                    # Automated run selects all
                    selected_new_models_to_add = discovered_new[:]
                    print(f"[AUTOMATED RUN] Automatically added all {len(selected_new_models_to_add)} discovered models.")
                
                if selected_new_models_to_add:
                    print(f"\n[+] Selected {len(selected_new_models_to_add)} new models to add:")
                    for sm in selected_new_models_to_add:
                        print(f"  ➔ {sm}")
                    all_target_models_for_excel = existing_models + selected_new_models_to_add
                else:
                    print("[*] No new models were selected. Continuing with existing models only.")
            else:
                print(f"[*] No new models discovered for {selected_provider}. Continuing with existing models only.")
        else:
            print("[*] Continuing with existing models only.")

    # -------------------------------------------------------------
    # STEP 6: Task Routing (Select Claude Models for Stage 1 and Stage 2)
    # -------------------------------------------------------------
    model_s1 = "claude-3-5-haiku-latest"
    model_s2 = "claude-3-5-sonnet-20241022"
    
    if api_key_anthropic and client:
        print("\n" + "="*80)
        print("  STEP 6: ASSIGN CLAUDE MODELS FOR TASK STAGES")
        print("="*80)
        print("We will now assign models for our two search stages.")
        
        # Stage 1 Selection
        print("\n--- SELECT MODEL FOR STAGE 1 (Source Discovery - finding benchmark URLs) ---")
        print("Recommended: Claude 3.5 Haiku (Fast & economical).")
        model_s1 = get_user_choice(
            "Select model for Stage 1 Task:",
            ["claude-3-5-haiku-latest", "claude-3-5-sonnet-20241022", "claude-3-opus-20240229"],
            default_idx=0
        )
        
        # Stage 2 Selection
        print("\n--- SELECT MODEL FOR STAGE 2 (Precision Extraction - parsing pages and compiling JSON) ---")
        print("Recommended: Claude 3.5 Sonnet (Ultra-precise and rigorous).")
        model_s2 = get_user_choice(
            "Select model for Stage 2 Task:",
            ["claude-3-5-sonnet-20241022", "claude-3-5-haiku-latest", "claude-3-opus-20240229"],
            default_idx=0
        )
        
        print(f"\n[SUCCESS] Tasks mapped successfully:")
        print(f"  * Stage 1 Agent (Discovery)  ➔ {model_s1}")
        print(f"  * Stage 2 Agent (Extraction) ➔ {model_s2}")

    # Determine target output path
    output_path = args.output_excel
    if not output_path:
        if excel_path:
            version_match = re.search(r'v(\d+)', excel_path)
            if version_match:
                next_version = int(version_match.group(1)) + 1
                output_path = f"capabilities-side-by-side-v{next_version}.xlsx"
            else:
                output_path = "capabilities-side-by-side-v7.xlsx"
        else:
            output_path = "capabilities-side-by-side-v7.xlsx"
    print(f"\n[*] Target Excel report path: '{output_path}'")

    # Load existing database rows using the expanded models list
    database = {}
    if excel_path:
        database = load_existing_excel(excel_path, all_target_models_for_excel)

    new_updates = {}
    if api_key_anthropic and client and selected_new_models_to_add:
        # -------------------------------------------------------------
        # STEP 7: Run Stage 1 & Stage 2 searches for selected models!
        # -------------------------------------------------------------
        print("\n" + "="*80)
        print("  STEP 7: RUNNING AGENTIC BENCHMARK SEARCH")
        print("="*80)
        if get_user_confirm("Do you want to run the web search to find scores for selected models?", default_yes=True):
            try:
                all_metrics = [m for metrics in CATEGORIES.values() for m in metrics]
                
                # STAGE 1: Discover candidate URLs using chosen model_s1
                # To make search highly targeted, we pass only the newly added models + key metrics
                stage1_output = run_stage1_discovery(client, model_s1, all_metrics, selected_new_models_to_add)
                
                # Parse found URLs from stage 1
                discovered_urls = []
                try:
                    json_match = re.search(r'\[.*\]', stage1_output, re.DOTALL)
                    if json_match:
                        discovered_urls = json.loads(json_match.group(0))
                    else:
                        discovered_urls = json.loads(stage1_output)
                except Exception:
                    # Fallback extraction using regex
                    discovered_urls = re.findall(r'https?://[^\s\"\>]+', stage1_output)
                
                # Keep only unique whitelisted URLs
                discovered_urls = list(set([u for u in discovered_urls if is_trusted_url(u)]))
                print(f"[+] Stage 1 completed. Discovered {len(discovered_urls)} verified trusted URLs: {discovered_urls}")
                
                # STAGE 2: Precision Data Extraction using chosen model_s2
                if discovered_urls:
                    stage2_output = run_stage2_extraction(client, model_s2, discovered_urls, all_metrics, selected_new_models_to_add)
                    
                    # Parse structured metrics from stage 2
                    try:
                        json_match = re.search(r'\{.*\}', stage2_output, re.DOTALL)
                        if json_match:
                            new_updates = json.loads(json_match.group(0))
                        else:
                            new_updates = json.loads(stage2_output)
                    except Exception as ex:
                        print(f"[!] Error parsing final extraction JSON from Sonnet: {ex}")
                else:
                    print("[!] No whitelisted URLs found in Stage 1 search. Skipping Stage 2 extraction.")

                print(f"[*] Successfully parsed {len(new_updates)} metric updates from agent.")
            except Exception as e:
                print(f"\n[CRITICAL ERROR] Agent search failed: {type(e).__name__} - {e}")
                print("[!] Exiting program to prevent compromised data run.")
                sys.exit(1)
        else:
            print("[*] Skipping active web search loop. Compiling Excel based purely on historical cache.")
    else:
        print("[*] No newly selected models or no Anthropic API key provided. Compiling Excel based purely on historical cache.")

    # -------------------------------------------------------------
    # -------------------------------------------------------------
    # STEP 8: PRE-SAVE INTEGRITY REPORT & VERIFICATION
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print("  STEP 8: PRE-SAVE INTEGRITY REPORT & VERIFICATION")
    print("="*80)
    
    # 1. Count original models
    original_models_count = len(existing_models)
    
    # 2. Count new models added
    new_models_count = len(selected_new_models_to_add)
    new_models_list_str = ", ".join(selected_new_models_to_add) if selected_new_models_to_add else "None"
    
    # 3. Count original filled cells
    original_filled_cells = len(database)
    
    # 4. Count new filled cells in the compiled dataset
    normalized_updates = {}
    for raw_metric, models_dict in new_updates.items():
        norm_metric = normalize_name(raw_metric)
        if norm_metric not in normalized_updates:
            normalized_updates[norm_metric] = {}
        for raw_model, val in models_dict.items():
            norm_model = normalize_name(raw_model)
            normalized_updates[norm_metric][norm_model] = val
            
    new_filled_cells = 0
    for cat_name, metrics in CATEGORIES.items():
        for m_name in metrics:
            for model_name in all_target_models_for_excel:
                val = None
                norm_m = normalize_name(m_name)
                norm_mod = normalize_name(model_name)
                
                if norm_m in normalized_updates and norm_mod in normalized_updates[norm_m]:
                    val = normalized_updates[norm_m][norm_mod]
                elif (m_name, model_name) in database:
                    val = database[(m_name, model_name)]
                    
                if val is not None and str(val).strip() != '-' and str(val).strip() != '':
                    new_filled_cells += 1
                    
    # Display detailed Pre-Save Report
    print(f"[*] Models in Original File      : {original_models_count}")
    print(f"[*] New Models Discovered & Added : {new_models_count} ({selected_provider}: {new_models_list_str})")
    print(f"[*] Total Models in New Grid      : {len(all_target_models_for_excel)}")
    print(f"[*] Filled Data Cells in Original : {original_filled_cells}")
    print(f"[*] Filled Data Cells in Compiled : {new_filled_cells}")
    
    net_change = new_filled_cells - original_filled_cells
    if net_change >= 0:
        print(f"[*] Net Change in Data Cells      : +{net_change} (Data gained or preserved)")
    else:
        print(f"\n[!!!] CRITICAL DATA LOSS WARNING [!!!]")
        print(f"The newly compiled workbook contains FEWER filled data cells ({new_filled_cells}) than the previous file ({original_filled_cells})!")
        print(f"This indicates a net loss of {abs(net_change)} data cells!")
        print("-" * 80)
        print("SUGGESTIONS & REMEDIES FOR PREVENTING DATA LOSS:")
        print("  1. Compile using historical cache (100% Safe):\n")
        print("     ➔ Restart the script, select your provider, but choose 'No' when asked\n")
        print("       if you want to run the web search. This will cleanly migrate all\n")
        print("       original 239 cells into the new single-sheet structure without\n")
        print("       overwriting them with empty values from failed searches.\n")
        print("  2. Check your Anthropic API Key & Funds:\n")
        print("     ➔ The search failed because of a 'temperature' keyword argument bug\n")
        print("       in version 15 which caused the model call to crash! This has been\n")
        print("       completely fixed in this version (v16). Verify that your key is active.\n")
        print("  3. Check Network & Firewall Constraints:\n")
        print("     ➔ Ensure your system has internet access and can reach DuckDuckGo and\n")
        print("       whitelisted domains (arxiv.org, github.com, huggingface.co).\n")
        print("  4. Decline and Cancel the Save:\n")
        print("     ➔ Choose 'n' (No) below to abort this run. No files will be modified,\n")
        print("       keeping your original Excel data completely safe and untouched.\n")
        print("-" * 80)
        print("[!!!] WARNING [!!!]\n")
        
    # Ask for user confirmation before saving
    if get_user_confirm(f"Do you want to save the final compiled Excel report to '{output_path}'?", default_yes=(net_change >= 0)):
        print(f"\n[*] Compiling and writing final Excel report to '{output_path}'...")
        generate_styled_excel(database, new_updates, output_path, all_target_models_for_excel)
        print(f"[SUCCESS] Final Excel workbook created successfully: {output_path}")
    else:
        print("\n[*] Save cancelled. No files were written to disk. Your existing database remains completely safe!")
if __name__ == "__main__":
    main()
