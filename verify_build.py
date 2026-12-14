# -*- coding: utf-8 -*-
"""CI & local pre-build verification for Personal AI Studio."""
import os
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
PB_DIR = os.path.join(ROOT, "portage_bill_studio")
if PB_DIR not in sys.path:
    sys.path.insert(0, PB_DIR)


def main() -> None:
    from core.ai_providers import run_ai_request, format_active_ai_summary
    from core.app_updater import parse_version_tuple, is_newer_version, _build_github_api_headers
    from core.storage import APP_VERSION, default_settings, load_qa_chats, save_qa_chats
    from core.rag_kb import LocalKnowledgeBase
    from core.ai_data_sync import sync_builtin_and_app_data_to_kb
    from core.dictionary_engine import BilingualDictionaryEngine
    from core.ollama_manager import EmbeddedOllamaManager
    from core.hardware_profile import resolve_effective_ram_profile, smart_select_ollama_model
    from core.doc_tools import (
        convert_pdf_to_word,
        convert_pdf_to_excel,
        translate_document_file,
        export_chat_to_word,
        export_chat_to_markdown,
        export_chat_to_pdf,
        merge_pdfs,
        split_pdf,
    )
    from core.markdown_renderer import markdown_to_html
    from workbook_manager import WorkbookManager
    from form_generator import generate_new_portage_bill_workbook, inspect_any_excel_for_portage_bill
    from maritime_lop_studio.core.docx_engine import MaritimeFormEngine
    from maritime_lop_studio.core.ai_lop_assistant import draft_lop_with_ai
    from maritime_lop_studio.core.coord_utils import parse_lat_long, format_lat_long

    # Verify Updater & Hardware RAM profile
    assert "github_token" in default_settings()["updater"]
    assert is_newer_version("v9.9.9", APP_VERSION)
    hp = resolve_effective_ram_profile({"ollama": {"ram_profile": "8gb_eco"}})
    assert hp["num_ctx"] == 4096 and hp["kv_cache_type"] == "q8_0"

    # Verify Portage Bill template
    pb_xlsx = os.path.join(PB_DIR, "PORTAGE_BILL_AND_SALARY_SLIP_MV_QUEEN_BAY_NOV_2026_V6.xlsx")
    wm = WorkbookManager(pb_xlsx)
    assert len(wm.wb.sheetnames) >= 20

    # Verify Maritime LOP & Lat/Long coordinate formatting
    cp = parse_lat_long("23-12.4S 046-24.8W")
    expected_coord = "Lat. 23\u00b012.4' S, Long. 046\u00b024.8' W"
    assert cp and format_lat_long(**cp) == expected_coord

    lop_eng = MaritimeFormEngine()
    assert len(lop_eng.forms) >= 68
    res = draft_lop_with_ai(
        lop_eng,
        "stevedore damaged ship crane",
        {"ai_settings": {"mode": "offline_builtin"}},
        kb=None,
    )
    assert res.get("spec") and res["spec"].get("title_en")

    print(
        f"Verified v{APP_VERSION} | Portage Bill sheets: {len(wm.wb.sheetnames)} | "
        f"LOP forms: {len(lop_eng.forms)} | 8GB Eco ctx: {hp['num_ctx']}"
    )


if __name__ == "__main__":
    main()
