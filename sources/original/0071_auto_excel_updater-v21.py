#!/usr/bin/env python3
"""
auto_excel_updater-v20.py
-------------------------------------------------------------------------
An autonomous, interactive, whitelisted-only research agent and Excel updater.
Uses a dual-model, multi-stage retrieval architecture with strict domain
filtering and fully interactive user decisions.

- Step 1: User selects Provider (No skip, fully mandatory).
- Step 2: Prompt for API Key for that selected provider.
- Step 3: Fetch list of active available models DIRECTLY from API (No fallback, with manual/exit options on fail).
- Step 4: User assigns discovered models to Stage 1 and Stage 2 tasks.
- Step 5: Decision to dynamically expand Excel columns with discovered models.
- Step 6: Execute Stage 1 (Source Discovery) and Stage 2 (Precision Extraction).
- Step 7: Save compiled Excel report with Zero Data Loss Gate.

Version: 2.0.0 (September 2026) - English Version - Fully Interactive.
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
    if not name:
        return ""
    return re.sub(r'[^a-zA-Z0-9]', '', str(name)).lower()

def is_trusted_url(url):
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

# Define dynamic mappings and active api model listing
def match_api_model_to_excel_name(api_model_id):
    STATIC_MAP = {
        "claude-3-5-haiku-latest": "Claude_3.5_Haiku",
        "claude-3-5-sonnet-latest": "Claude_3.5_Sonnet",
        "claude-3-5-sonnet-20241022": "Claude_3.5_Sonnet",
        "claude-3-opus-20240229": "Claude_3_Opus",
        "claude-3-haiku-20240307": "Claude_3_Haiku",
        "gpt-4o": "GPT-4o",
        "gpt-4o-mini": "GPT-4o_mini",
        "gemini-1.5-pro": "Gemini_1.5_Pro",
        "gemini-1.5-flash": "Gemini_1.5_Flash",
    }
    if api_model_id in STATIC_MAP:
        return STATIC_MAP[api_model_id]
        
    norm_api = re.sub(r'[^a-zA-Z0-9]', '', api_model_id).lower()
    
    for excel_model in DEFAULT_MODELS:
        norm_excel = re.sub(r'[^a-zA-Z0-9]', '', excel_model).lower()
        if norm_api == norm_excel or norm_excel in norm_api or norm_api in norm_excel:
            return excel_model
            
    clean_parts = []
    for p in re.split(r'[^a-zA-Z0-9]', api_model_id):
        if p:
            if p.lower() in ("gpt", "claude", "gemini", "llama", "mistral", "ministral"):
                clean_parts.append(p.upper() if p.lower() == "gpt" else p.capitalize())
            else:
                clean_parts.append(p)
    return "_".join(clean_parts)


def discover_new_models_interactive(provider, api_key, existing_models, runner_model_name):
    print("\n" + "="*80)
    print(f"[PRE-STAGE] PROVIDER MODEL DISCOVERY (WEB SEARCH)")
    print(f"Model Selected for Search: {runner_model_name}")
    print(f"Provider to Scan: {provider}")
    print("="*80 + "\n")
    
    query = f"currently available API models list 2026 {provider} benchmark scores"
    search_results = perform_web_search(query)
    
    # Filter existing models for this provider
    existing_known = [m for m in existing_models if provider.lower() in m.lower() or 
                      (provider == "OpenAI" and "gpt" in m.lower()) or 
                      (provider == "Google" and "gemini" in m.lower()) or 
                      (provider == "Meta" and "llama" in m.lower()) or 
                      (provider == "Mistral" and ("mistral" in m.lower() or "ministral" in m.lower()))]
                      
    prompt = f"""
You are an expert systems clerk. Based on the search results below, extract a list of currently available active models for '{provider}' in their API or general deployment as of 2026.

Search Results:
{search_results}

Existing known models for this provider:
{existing_known}

INSTRUCTIONS:
1. Identify any NEW model names for {provider} that are not in the existing list but are mentioned in the search results as active API/benchmark models.
2. Clean and format the model names so they are safe and look like Excel headers (e.g. replacing spaces with underscores, using title casing where appropriate like 'Claude_Sonnet_5', 'Claude_Opus_5', 'Claude_Fable_5', 'GPT-5.4_Pro', 'GPT-5.6_Sol', 'Gemini_3.7_Flash', 'Llama_4_Maverick', 'Mistral_Large_3'). Do NOT output raw, date-stamped API IDs like 'claude-sonnet-4-5-20250929' or 'gpt-4o-2024-05-13'. Translate them to clean marketing/display names.
3. Respond ONLY with a clean JSON list of strings containing these new, cleaned model names. Do not include any explanation or markdown outside the JSON block.

JSON Output Format:
[
    "Clean_New_Model_Name_1",
    "Clean_New_Model_Name_2"
]
"""
    discovered = []
    try:
        if provider == "Anthropic":
            import anthropic
            client = anthropic.Anthropic(api_key=api_key)
            response = client.messages.create(
                model=runner_model_name,
                max_tokens=1000,
                messages=[{"role": "user", "content": prompt}]
            )
            resp_text = response.content[0].text
        elif provider == "OpenAI":
            import openai
            client = openai.OpenAI(api_key=api_key)
            response = client.chat.completions.create(
                model=runner_model_name,
                max_tokens=1000,
                messages=[{"role": "user", "content": prompt}]
            )
            resp_text = response.choices[0].message.content or ""
        else:
            print(f"[!] Warning: Model Discovery is not supported for provider '{provider}' in API mode.")
            return []
            
        json_match = re.search(r'\[.*\]', resp_text, re.DOTALL)
        if json_match:
            new_models = json.loads(json_match.group(0))
        else:
            new_models = json.loads(resp_text)
            
        for nm in new_models:
            nm_clean = nm.strip().replace(" ", "_").replace("-", "_")
            if nm_clean and nm_clean not in existing_models and nm_clean not in discovered:
                discovered.append(nm_clean)
                print(f"    [Discovered Model Candidate] {nm_clean}")
    except Exception as e:
        print(f"\n[CRITICAL ERROR] Error during model discovery for {provider}: {type(e).__name__} - {e}")
        print("[!] Exiting program due to API failure.")
        sys.exit(1)
        
    return discovered

def fetch_active_models_via_api(api_key, provider):
    print(f"[*] Attempting API connection to {provider} to fetch active model list...")
    if not api_key:
        print(f"[!] No API key provided for {provider}.")
        return []

    try:
        if provider == "Anthropic":
            import anthropic
            client = anthropic.Anthropic(api_key=api_key)
            response = client.models.list()
            models = [m.id for m in response.data]
            chat_models = [m for m in models if "claude" in m]
            return sorted(chat_models)
            
        elif provider == "OpenAI":
            import openai
            client = openai.OpenAI(api_key=api_key)
            response = client.models.list()
            models = [m.id for m in response.data]
            chat_models = [m for m in models if any(x in m.lower() for x in ["gpt-4", "gpt-3.5", "gpt-4o", "o1", "o3", "gpt-5"])]
            return sorted(chat_models)
            
        elif provider == "Google":
            import google.generativeai as genai
            genai.configure(api_key=api_key)
            models = [m.name.replace("models/", "") for m in genai.list_models() if "generateContent" in m.supported_generation_methods]
            return sorted(models)
            
        elif provider == "Mistral":
            try:
                from mistralai import Mistral
                client = Mistral(api_key=api_key)
                response = client.models.list()
                models = [m.id for m in response.data]
                return sorted(models)
            except ImportError:
                import urllib.request
                import json
                req = urllib.request.Request(
                    "https://api.mistral.ai/v1/models",
                    headers={"Authorization": f"Bearer {api_key}"}
                )
                with urllib.request.urlopen(req, timeout=10) as resp:
                    data = json.loads(resp.read().decode())
                models = [m["id"] for m in data["data"]]
                return sorted(models)
        else:
            return []
    except Exception as e:
        print(f"\n[CRITICAL ERROR] Native API fetch failed: {type(e).__name__} - {e}")
        return []

def run_unified_agent_loop(provider, api_key, model_name, stage_num, system_prompt, target_metrics, target_models, discovered_urls=None):
    print(f"\n[*] Booting Stage {stage_num} Agent using {provider} model: '{model_name}'...")
    
    tools = []
    if stage_num == 1:
        tools = [
            {
                "name": "web_search",
                "description": "Searches the web for LLM benchmarks and leaderboards. Filters results to return ONLY links from trusted domains.",
                "input_schema": {
                    "type": "object",
                    "properties": {
                        "query": {
                            "type": "string",
                            "description": "Precise keywords to find high-authority pages, e.g., 'SWE-bench Verified leaderboard github 2026'."
                        }
                    },
                    "required": ["query"]
                }
            }
        ]
    elif stage_num == 2:
        tools = [
            {
                "name": "fetch_page",
                "description": "Downloads and reads text content from a whitelisted webpage. Strictly rejects unauthorized domains.",
                "input_schema": {
                    "type": "object",
                    "properties": {
                        "url": {
                            "type": "string",
                            "description": "The whitelisted URL of the page to parse."
                        }
                    },
                    "required": ["url"]
                }
            }
        ]

    # Initialize client
    if provider == "Anthropic":
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)
    elif provider == "OpenAI":
        import openai
        client = openai.OpenAI(api_key=api_key)
    else:
        print(f"[!] Critical Error: Unified Agent Loop is not yet supported for provider '{provider}' in API mode.")
        print("[!] Exiting program.")
        sys.exit(1)

    # Initialize messages
    messages = []
    user_initial = "Begin the agentic task loop now. Execute web searches/fetches on whitelisted domains as needed."
    if stage_num == 2 and discovered_urls:
        user_initial += f"\nDiscovered candidate URLs:\n{json.dumps(discovered_urls, indent=2)}"
        
    messages.append({"role": "user", "content": user_initial})
    
    max_turns = 12
    current_turn = 0
    response_text = ""

    while current_turn < max_turns:
        current_turn += 1
        print(f"[*] [Stage {stage_num}] Agent Turn {current_turn}/{max_turns}...")
        
        try:
            if provider == "Anthropic":
                response = client.messages.create(
                    model=model_name,
                    max_tokens=4000,
                    system=system_prompt,
                    tools=tools,
                    messages=messages
                )
                response_text = ""
                tool_requests = []
                for block in response.content:
                    if block.type == "text":
                        response_text += block.text
                    elif block.type == "tool_use":
                        tool_requests.append({
                            "id": block.id,
                            "name": block.name,
                            "input": block.input
                        })
            elif provider == "OpenAI":
                openai_tools = []
                for t in tools:
                    openai_tools.append({
                        "type": "function",
                        "function": {
                            "name": t["name"],
                            "description": t["description"],
                            "parameters": t["input_schema"]
                        }
                    })
                openai_messages = [{"role": "system", "content": system_prompt}] + messages
                response = client.chat.completions.create(
                    model=model_name,
                    max_tokens=4000,
                    messages=openai_messages,
                    tools=openai_tools
                )
                msg = response.choices[0].message
                response_text = msg.content or ""
                tool_requests = []
                if msg.tool_calls:
                    for tc in msg.tool_calls:
                        tool_requests.append({
                            "id": tc.id,
                            "name": tc.function.name,
                            "input": json.loads(tc.function.arguments)
                        })
        except Exception as e:
            print(f"\n[CRITICAL ERROR] API call failed in Stage {stage_num}: {type(e).__name__} - {e}")
            print("[!] Exiting program to prevent compromised data run.")
            sys.exit(1)

        if not tool_requests:
            print(f"[+] [Stage {stage_num}] completed task and emitted final payload.")
            return response_text

        # Append assistant's response to history
        if provider == "Anthropic":
            assistant_content = []
            if response_text:
                assistant_content.append({"type": "text", "text": response_text})
            for tr in tool_requests:
                assistant_content.append({
                    "type": "tool_use",
                    "id": tr["id"],
                    "name": tr["name"],
                    "input": tr["input"]
                })
            messages.append({"role": "assistant", "content": assistant_content})
        else: # OpenAI
            assistant_msg = {"role": "assistant", "content": response_text}
            openai_tc = []
            for tr in tool_requests:
                openai_tc.append({
                    "id": tr["id"],
                    "type": "function",
                    "function": {
                        "name": tr["name"],
                        "arguments": json.dumps(tr["input"])
                    }
                })
            assistant_msg["tool_calls"] = openai_tc
            messages.append(assistant_msg)

        # Execute tool calls
        tool_responses = []
        for tr in tool_requests:
            if tr["name"] == "web_search":
                q = tr["input"].get("query")
                out = perform_web_search(q)
                if provider == "Anthropic":
                    tool_responses.append({
                        "type": "tool_result",
                        "tool_use_id": tr["id"],
                        "content": out
                    })
                else: # OpenAI
                    tool_responses.append({
                        "role": "tool",
                        "tool_call_id": tr["id"],
                        "name": tr["name"],
                        "content": out
                    })
            elif tr["name"] == "fetch_page":
                url = tr["input"].get("url")
                out = fetch_page(url)
                if provider == "Anthropic":
                    tool_responses.append({
                        "type": "tool_result",
                        "tool_use_id": tr["id"],
                        "content": out
                    })
                else: # OpenAI
                    tool_responses.append({
                        "role": "tool",
                        "tool_call_id": tr["id"],
                        "name": tr["name"],
                        "content": out
                    })

        if provider == "Anthropic":
            messages.append({"role": "user", "content": tool_responses})
        else: # OpenAI
            for tr_msg in tool_responses:
                messages.append(tr_msg)

    print(f"[!] [Stage {stage_num}] Reached maximum agent turns.")
    return response_text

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
    
    # Removed 'Skip' option entirely
    menu_providers = available_providers
    selected_provider = get_user_choice(
        "Select which provider's API you want to work with:",
        menu_providers,
        default_idx=0
    )

    all_target_models_for_excel = existing_models[:]
    selected_new_models_to_add = []
    selected_provider_key = None

    # -------------------------------------------------------------
    # STEP 2: Enter API Key for the Selected Provider
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print(f"  STEP 2: ENTER API KEY FOR {selected_provider.upper()}")
    print("="*80)
    print(f"We require your API Key for {selected_provider} to authenticate and fetch active models.")
    print("-------------------------------------------------------------")
    
    env_key_name = f"{selected_provider.upper()}_API_KEY"
    if selected_provider == "Anthropic":
        env_key_name = "ANTHROPIC_API_KEY"
    elif selected_provider == "Google":
        env_key_name = "GEMINI_API_KEY"
        
    default_env_key = os.environ.get(env_key_name)
    is_interactive = sys.stdin.isatty()
    
    if default_env_key:
        print(f"[*] Auto-detected {env_key_name} in environment variables.")
        if get_user_confirm(f"Do you want to use this detected key for {selected_provider}?", default_yes=True):
            selected_provider_key = default_env_key
            
    if not selected_provider_key:
        if is_interactive:
            selected_provider_key = input(f"Enter your {selected_provider} API Key: ").strip()
        else:
            if default_env_key:
                print(f"[*] Non-interactive mode. Using pre-detected environment key: {env_key_name}")
                selected_provider_key = default_env_key
            else:
                print(f"[!] Non-interactive mode and no {env_key_name} found.")
                
    if not selected_provider_key:
        print(f"\n[CRITICAL ERROR] Missing API Key: {selected_provider} API Key is required to run API workflows.")
        print("[!] Exiting program.")
        sys.exit(1)

    # -------------------------------------------------------------
    # STEP 3: Retrieve actual models list from Provider API
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print(f"  STEP 3: FETCHING CURRENT MODELS VIA {selected_provider.upper()} API")
    print("="*80)
    
    discovered_api_models = fetch_active_models_via_api(selected_provider_key, selected_provider)
    
    if discovered_api_models:
        print(f"\n[SUCCESS] Retrieved {len(discovered_api_models)} active models via {selected_provider} API:")
        for idx, m in enumerate(discovered_api_models, 1):
            print(f"  [{idx}] {m}")
    else:
        print(f"\n[!] Model Discovery could not retrieve any active model names via the {selected_provider} API.")
        print("This indicates a bad API Key, network blockage, or an API error.")
        print("\nWhat would you like to do?")
        print("  [1] Enter model names manually (comma-separated list)")
        print("  [2] Exit the program")
        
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
                    manual_input = input("\nEnter model names, comma-separated (e.g. 'Claude_Sonnet_5, Claude_Fable_5'): ").strip()
                    if manual_input:
                        discovered_api_models = [m.strip() for m in manual_input.split(",") if m.strip()]
                        print(f"[+] Manually registered {len(discovered_api_models)} models.")
                        break
                    else:
                        print("[!] Input cannot be empty.")
            else:
                print("[!] Non-interactive mode. Cannot take manual input. Exiting.")
                sys.exit(1)
        else:
            print("\n[CRITICAL ERROR] API model retrieval returned 0 models and user chose to exit.")
            sys.exit(1)

    # -------------------------------------------------------------
    # STEP 4: Choose model to connect to for Stage 1 and Stage 2
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print("  STEP 4: INTERACTIVE DUAL-MODEL TASK ROUTING")
    print("="*80)
    print("Our search is split into two distinct stages. Please assign a model for each from the retrieved list:")
    
    # Select Model for Stage 1 (Source Discovery)
    print("\n--- SELECT MODEL FOR STAGE 1 (Source Discovery / Web Search) ---")
    print("Recommended: Haiku or equivalent budget model.")
    default_s1_idx = 0
    for idx, m in enumerate(discovered_api_models):
        if any(x in m.lower() for x in ["haiku", "mini", "flash"]):
            default_s1_idx = idx
            break
            
    model_s1 = get_user_choice(
        "Select Model for Stage 1 Task:",
        discovered_api_models,
        default_idx=default_s1_idx
    )
    
    # Select Model for Stage 2 (Precision Extraction)
    print("\n--- SELECT MODEL FOR STAGE 2 (Precision Extraction / JSON Compile) ---")
    print("Recommended: Sonnet or equivalent flagship model.")
    default_s2_idx = 0
    for idx, m in enumerate(discovered_api_models):
        if any(x in m.lower() for x in ["sonnet", "pro", "large", "gpt-4"]):
            default_s2_idx = idx
            break
            
    model_s2 = get_user_choice(
        "Select Model for Stage 2 Task:",
        discovered_api_models,
        default_idx=default_s2_idx
    )
    
    print(f"\n[SUCCESS] Tasks mapped successfully:")
    print(f"  * Stage 1 Agent (Discovery)  ➔ {model_s1}")
    print(f"  * Stage 2 Agent (Extraction) ➔ {model_s2}")

    # -------------------------------------------------------------
    # STEP 5: Dynamic Column Expansion (Web-Search Discovery)
    # -------------------------------------------------------------
    print("\n" + "="*80)
    print("  STEP 5: DYNAMIC COLUMN EXPANSION")
    print("="*80)
    
    # Run dynamic web-search model discovery using selected model_s1 to find standard marketing/general names!
    discovered_new_general_models = discover_new_models_interactive(
        selected_provider, 
        selected_provider_key, 
        existing_models, 
        model_s1
    )
    
    selected_new_models_to_add = []
    if discovered_new_general_models:
        print(f"\n[SUCCESS] Discovered {len(discovered_new_general_models)} general model names for {selected_provider} on the web:")
        for idx, m in enumerate(discovered_new_general_models, 1):
            print(f"  [{idx}] {m}")
            
        print("\nChoose which of these discovered general models you want to add to your Excel columns and search benchmark scores for:")
        is_interactive = sys.stdin.isatty()
        if is_interactive:
            while True:
                choice = input("\nEnter comma-separated numbers (e.g. '1,3') or 'all' to select all (default is all): ").strip().lower()
                if not choice or choice == 'all':
                    selected_new_models_to_add = discovered_new_general_models[:]
                    break
                try:
                    indices = [int(i.strip()) for i in choice.split(",") if i.strip()]
                    valid = True
                    selected_temp = []
                    for idx in indices:
                        if 1 <= idx <= len(discovered_new_general_models):
                            selected_temp.append(discovered_new_general_models[idx - 1])
                        else:
                            print(f"Invalid index: {idx}")
                            valid = False
                    if valid and selected_temp:
                        selected_new_models_to_add = selected_temp
                        break
                except ValueError:
                    print("Invalid input format. Use numbers separated by commas.")
        else:
            selected_new_models_to_add = discovered_new_general_models[:]
            print(f"[AUTOMATED RUN] Automatically added all {len(selected_new_models_to_add)} discovered models.")
            
        if selected_new_models_to_add:
            print(f"\n[+] Selected {len(selected_new_models_to_add)} new models to add:")
            for sm in selected_new_models_to_add:
                print(f"  ➔ {sm}")
            all_target_models_for_excel = existing_models + selected_new_models_to_add
            print(f"[+] Expanded table headers. Total active models: {len(all_target_models_for_excel)}")
        else:
            all_target_models_for_excel = existing_models[:]
            print("[*] No new models were selected. Continuing with existing models only.")
    else:
        # Prompt to enter model names manually if discovery returned empty or failed
        print(f"\n[!] Model Discovery did not find any newly released general model names for {selected_provider} on the web.")
        print("This might be due to temporary network issues, empty search results, or a search parsing error.")
        print("\nWhat would you like to do?")
        print("  [1] Enter general model names manually (comma-separated list, e.g. 'Claude_Fable_5, Claude_Opus_5')")
        print("  [2] Continue with existing models only")
        
        user_action = "2"
        is_interactive = sys.stdin.isatty()
        if is_interactive:
            while True:
                user_action = input("Select option [1-2] (default: 2): ").strip()
                if not user_action:
                    user_action = "2"
                if user_action in ("1", "2"):
                    break
                print("Invalid selection. Please enter 1 or 2.")
        else:
            print("[AUTOMATED RUN] Defaulted to Option 2 (Continue).")
            user_action = "2"
            
        if user_action == "1":
            if is_interactive:
                while True:
                    manual_input = input("\nEnter clean model names, comma-separated (e.g. 'Claude_Fable_5, Claude_Opus_5'): ").strip()
                    if manual_input:
                        manual_list = [m.strip().replace(" ", "_").replace("-", "_") for m in manual_input.split(",") if m.strip()]
                        unique_manual = []
                        for m_m in manual_list:
                            if m_m and m_m not in existing_models and m_m not in unique_manual:
                                unique_manual.append(m_m)
                        if unique_manual:
                            selected_new_models_to_add = unique_manual
                            all_target_models_for_excel = existing_models + selected_new_models_to_add
                            print(f"[+] Manually added {len(selected_new_models_to_add)} models: {selected_new_models_to_add}")
                            break
                        else:
                            print("[!] All entered models already exist in the database or are invalid. Please try again.")
                    else:
                        print("[!] Input cannot be empty.")
            else:
                print("[!] Non-interactive mode. Cannot take manual input. Continuing with existing models only.")
                all_target_models_for_excel = existing_models[:]
        else:
            all_target_models_for_excel = existing_models[:]
            print("[*] Continuing with existing models only.")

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

    # Load existing database rows
    database = {}
    if excel_path:
        database = load_existing_excel(excel_path, all_target_models_for_excel)

    new_updates = {}
    # We only run search if there's an API Key and models were selected to expand
    if selected_provider_key and selected_new_models_to_add:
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
                # Build system prompt dynamically
                s1_system_prompt = f"You are an autonomous Source Discovery Agent. Your task is to find high-authority web pages containing the latest benchmark results on our trusted domains: {', '.join(TRUSTED_DOMAINS)} for our target models: {', '.join(selected_new_models_to_add)} and metrics: {', '.join(all_metrics[:10])}. Output a clean JSON array of strings containing ONLY candidate URLs. Do not add conversational text outside of the JSON block."
                
                stage1_output = run_unified_agent_loop(
                    provider=selected_provider,
                    api_key=selected_provider_key,
                    model_name=model_s1,
                    stage_num=1,
                    system_prompt=s1_system_prompt,
                    target_metrics=all_metrics,
                    target_models=selected_new_models_to_add
                )
                
                # Parse found URLs from stage 1
                discovered_urls = []
                try:
                    json_match = re.search(r'\[.*\]', stage1_output, re.DOTALL)
                    if json_match:
                        discovered_urls = json.loads(json_match.group(0))
                    else:
                        discovered_urls = json.loads(stage1_output)
                except Exception:
                    discovered_urls = re.findall(r'https?://[^\s\"\'\>]+', stage1_output)
                
                # Keep only unique whitelisted URLs
                discovered_urls = list(set([u for u in discovered_urls if is_trusted_url(u)]))
                print(f"[+] Stage 1 completed. Discovered {len(discovered_urls)} verified trusted URLs: {discovered_urls}")
                
                # STAGE 2: Precision Data Extraction using chosen model_s2
                if discovered_urls:
                    s2_system_prompt = f"You are an autonomous Precision Data Extraction Agent. Your task is to download and read specific whitelisted pages, find exact scores, and compile them into a structured update JSON for our target models: {', '.join(selected_new_models_to_add)} and benchmarks: {', '.join(all_metrics)}. Compile all results into a single clean JSON object like: {{ \"Metric Name\": {{ \"Model_Name\": \"Value\" }} }}."
                    
                    stage2_output = run_unified_agent_loop(
                        provider=selected_provider,
                        api_key=selected_provider_key,
                        model_name=model_s2,
                        stage_num=2,
                        system_prompt=s2_system_prompt,
                        target_metrics=all_metrics,
                        target_models=selected_new_models_to_add,
                        discovered_urls=discovered_urls
                    )
                    
                    # Parse structured metrics from stage 2
                    try:
                        json_match = re.search(r'\{.*\}', stage2_output, re.DOTALL)
                        if json_match:
                            new_updates = json.loads(json_match.group(0))
                        else:
                            new_updates = json.loads(stage2_output)
                    except Exception as ex:
                        print(f"[!] Error parsing final extraction JSON: {ex}")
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
        print("[*] No newly selected models or no API key provided. Compiling Excel based purely on historical cache.")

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
        print("     ➔ Restart the script, but do not select to run the active web search.\n")
        print("       This will cleanly migrate all original 239 cells into the new single-sheet\n")
        print("       structure without overwriting them with empty fields.\n")
        print("  2. Check your API Key & Funds:\n")
        print("     ➔ Verify that your key is active and has sufficient credits.\n")
        print("  3. Check Network & Firewall Constraints:\n")
        print("     ➔ Ensure your system can reach the selected API and whitelisted domains.\n")
        print("  4. Decline and Cancel the Save:\n")
        print("     ➔ Choose 'n' (No) below to abort this run. No files will be modified.\n")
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
