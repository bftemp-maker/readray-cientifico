import io
import json
import os
import random
import re
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

import fitz  # PyMuPDF
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Cm, Inches, Pt, RGBColor
from google import genai
from google.genai import types
from PIL import Image


# =============================================================================
# CONFIGURAÇÃO DA PÁGINA E ESTILO EDITORIAL (ESTILO READRAY)
# =============================================================================
st.set_page_config(
    page_title="ReadRay Científico — Leitura Auditada de PDFs",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_MODELS = [
    "gemini-3.8-flash",
    "gemini-3.8-pro",
    "gemini-2.5-flash-lite",
    "gemini-2.5-pro",
    "gemini-2.0-flash",
]

EDITORIAL_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Newsreader:ital,opsz,wght@0,6..72,400;0,6..72,500;0,6..72,600;0,6..72,700;1,6..72,400&family=Inter:wght@400;500;600;700&display=swap');

:root {
    --bg-paper: #FAF9F5;
    --bg-card: #FFFFFF;
    --bg-subtle: #F2F0E8;
    --border-soft: #E6E3D8;
    --text-main: #18181B;
    --text-muted: #52525B;
    --accent-dark: #18181B;
    --accent-olive: #5C6B2F;
    --accent-olive-bg: #EEF3DF;
}

.stApp {
    background-color: var(--bg-paper);
    color: var(--text-main);
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
}

[data-testid="stSidebar"] {
    background-color: #F4F2EB;
    border-right: 1px solid var(--border-soft);
}

.editorial-title {
    font-family: 'Newsreader', Georgia, serif;
    font-size: 2.35rem;
    font-weight: 600;
    line-height: 1.18;
    color: #111111;
    margin-bottom: 0.4rem;
    letter-spacing: -0.015em;
}

.editorial-meta {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin: 0.6rem 0 1.4rem 0;
}

.meta-pill {
    display: inline-flex;
    align-items: center;
    padding: 4px 11px;
    border-radius: 999px;
    background: #FFFFFF;
    border: 1px solid var(--border-soft);
    font-size: 0.80rem;
    color: #52525B;
    font-weight: 500;
}

.section-badge {
    display: inline-block;
    background: #18181B;
    color: #FFFFFF;
    font-family: 'Inter', sans-serif;
    font-size: 0.74rem;
    font-weight: 600;
    padding: 3px 8px;
    border-radius: 5px;
    margin-bottom: 6px;
    letter-spacing: 0.03em;
}

.section-heading {
    font-family: 'Newsreader', Georgia, serif;
    font-size: 1.75rem;
    font-weight: 600;
    color: #111111;
    margin: 0.15rem 0 0.9rem 0;
    line-height: 1.25;
}

.subsection-heading {
    font-family: 'Newsreader', Georgia, serif;
    font-size: 1.25rem;
    font-weight: 600;
    color: #27272A;
    margin: 1.35rem 0 0.65rem 0;
}

.glance-card {
    background: var(--bg-card);
    border: 1px solid var(--border-soft);
    border-radius: 12px;
    padding: 1.35rem 1.5rem;
    margin: 1.1rem 0 1.8rem 0;
}

.glance-title {
    font-family: 'Newsreader', Georgia, serif;
    font-size: 1.35rem;
    font-weight: 600;
    margin-bottom: 0.85rem;
    color: #111111;
}

.glance-row {
    display: grid;
    grid-template-columns: 115px 1fr;
    gap: 12px;
    padding: 0.55rem 0;
    border-top: 1px solid #F0EDE4;
    font-size: 0.95rem;
    line-height: 1.55;
}

.glance-label {
    font-weight: 700;
    color: #18181B;
}

.glance-val {
    color: #27272A;
}

.item-block {
    margin-bottom: 0.9rem;
    line-height: 1.68;
    font-size: 0.97rem;
    color: #1F1F23;
}

.subitem-list {
    margin: 0.35rem 0 0.6rem 1.35rem;
    padding-left: 0.85rem;
    border-left: 2px solid #E6E3D8;
}

.subitem-line {
    margin-bottom: 0.42rem;
    line-height: 1.62;
    font-size: 0.94rem;
    color: #2E2E33;
}

.page-tag {
    display: inline-block;
    background: #EFECE3;
    color: #52525B;
    font-size: 0.72rem;
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 4px;
    margin-left: 5px;
    vertical-align: middle;
}

.callout-box {
    background: #F2F0E8;
    border-left: 3px solid #18181B;
    border-radius: 8px;
    padding: 0.95rem 1.15rem;
    margin: 1rem 0 1.2rem 0;
    font-size: 0.93rem;
    line-height: 1.58;
}

.callout-title {
    font-weight: 700;
    margin-bottom: 0.3rem;
    color: #111111;
}

.figure-caption {
    font-size: 0.86rem;
    color: #52525B;
    margin-top: 0.6rem;
    line-height: 1.5;
}

.equation-box {
    background: #FFFFFF;
    border: 1px solid var(--border-soft);
    border-radius: 8px;
    padding: 0.7rem 1rem;
    margin: 0.75rem 0;
    font-family: 'Georgia', serif;
    font-size: 0.98rem;
    color: #111111;
    text-align: center;
}

.divider-editorial {
    border: none;
    border-top: 1px solid var(--border-soft);
    margin: 1.7rem 0;
}

.empty-hero {
    background: #FFFFFF;
    border: 1px dashed #D4D0C4;
    border-radius: 16px;
    padding: 2.6rem 2rem;
    text-align: center;
    margin-top: 1rem;
}

.empty-hero h2 {
    font-family: 'Newsreader', Georgia, serif;
    font-size: 1.9rem;
    color: #111111;
    margin-bottom: 0.5rem;
}

.empty-hero p {
    color: #52525B;
    font-size: 0.96rem;
    max-width: 620px;
    margin: 0 auto;
    line-height: 1.6;
}
</style>
"""
st.markdown(EDITORIAL_CSS, unsafe_allow_html=True)


# =============================================================================
# UTILITÁRIOS DE PDF (TEXTO, PÁGINAS E RECORTE DE FIGURAS ORIGINAIS)
# =============================================================================
def extract_pdf_pages_text(pdf_bytes: bytes) -> List[Dict[str, Any]]:
    """Extrai o texto página por página usando PyMuPDF para conferência e consulta."""
    pages_data: List[Dict[str, Any]] = []
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        for idx, page in enumerate(doc):
            raw_text = page.get_text("text") or ""
            pages_data.append(
                {
                    "page_num": idx + 1,
                    "width": float(page.rect.width),
                    "height": float(page.rect.height),
                    "text": raw_text.strip(),
                }
            )
    finally:
        doc.close()
    return pages_data


def render_pdf_page_image(pdf_bytes: bytes, page_num: int, dpi: int = 180) -> Image.Image:
    """Renderiza uma página específica do PDF em imagem PIL."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        safe_idx = max(0, min(page_num - 1, len(doc) - 1))
        page = doc[safe_idx]
        zoom = dpi / 72.0
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        return img
    finally:
        doc.close()


def crop_figures_from_pdf(
    pdf_bytes: bytes,
    figures_meta: List[Dict[str, Any]],
    dpi: int = 230,
) -> Dict[str, Dict[str, Any]]:
    """
    Recorta as figuras originais do PDF em alta resolução a partir das coordenadas
    normalizadas [ymin, xmin, ymax, xmax] (escala 0..1000) retornadas pela visão do modelo.
    Inclui fallback inteligente usando blocos de imagem do PyMuPDF se necessário.
    """
    cropped_map: Dict[str, Dict[str, Any]] = {}
    if not figures_meta:
        return cropped_map

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        num_pages = len(doc)
        page_cache: Dict[int, Image.Image] = {}

        for fig in figures_meta:
            fig_id = str(fig.get("id") or fig.get("numero") or "").strip()
            if not fig_id:
                continue

            try:
                page_num = int(fig.get("pagina", 1))
            except (TypeError, ValueError):
                page_num = 1
            page_num = max(1, min(page_num, num_pages))

            if page_num not in page_cache:
                page = doc[page_num - 1]
                zoom = dpi / 72.0
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                page_cache[page_num] = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

            page_img = page_cache[page_num]
            w, h = page_img.size

            bbox = fig.get("bbox_normalizado")
            cropped_img: Optional[Image.Image] = None

            if isinstance(bbox, list) and len(bbox) == 4:
                try:
                    ymin, xmin, ymax, xmax = [float(v) for v in bbox]
                    if 0 <= ymin < ymax <= 1000 and 0 <= xmin < xmax <= 1000:
                        pad_y = int(h * 0.012)
                        pad_x = int(w * 0.012)
                        top = max(0, int((ymin / 1000.0) * h) - pad_y)
                        left = max(0, int((xmin / 1000.0) * w) - pad_x)
                        bottom = min(h, int((ymax / 1000.0) * h) + pad_y)
                        right = min(w, int((xmax / 1000.0) * w) + pad_x)

                        if (right - left) >= 80 and (bottom - top) >= 60:
                            cropped_img = page_img.crop((left, top, right, bottom))
                except (TypeError, ValueError):
                    cropped_img = None

            if cropped_img is None:
                page = doc[page_num - 1]
                img_infos = page.get_image_info(xrefs=True)
                best_rect = None
                best_area = 0.0
                for info in img_infos:
                    r = fitz.Rect(info["bbox"])
                    area = r.width * r.height
                    if area > best_area and r.width > 60 and r.height > 60:
                        best_area = area
                        best_rect = r
                if best_rect is not None:
                    sx = w / float(page.rect.width)
                    sy = h / float(page.rect.height)
                    left = max(0, int(best_rect.x0 * sx) - 8)
                    top = max(0, int(best_rect.y0 * sy) - 8)
                    right = min(w, int(best_rect.x1 * sx) + 8)
                    bottom = min(h, int(best_rect.y1 * sy) + 8)
                    if (right - left) >= 80 and (bottom - top) >= 60:
                        cropped_img = page_img.crop((left, top, right, bottom))

            if cropped_img is not None:
                buf = io.BytesIO()
                cropped_img.save(buf, format="PNG")
                cropped_map[fig_id] = {
                    "id": fig_id,
                    "pagina": page_num,
                    "legenda": str(fig.get("legenda_traduzida") or fig.get("legenda_original") or ""),
                    "legenda_original": str(fig.get("legenda_original") or ""),
                    "png_bytes": buf.getvalue(),
                }
    finally:
        doc.close()

    return cropped_map


# =============================================================================
# CLIENTE GEMINI + DESCOBERTA DE MODELOS + PROTEÇÃO CONTRA 503/429/404
# =============================================================================
def parse_json_robust(raw_text: str) -> Dict[str, Any]:
    """Extrai e valida JSON mesmo quando o modelo envolve o texto em cercas ou comentários."""
    if not raw_text:
        raise ValueError("A IA retornou uma resposta vazia.")

    cleaned = raw_text.strip()
    fence_match = re.search(r"```(?:json)?\s*([\s\S]*?)```", cleaned)
    if fence_match:
        cleaned = fence_match.group(1).strip()

    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        pass

    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end != -1 and end > start:
        candidate = cleaned[start : end + 1]
        candidate = re.sub(r",\s*([}\]])", r"\1", candidate)
        return json.loads(candidate)

    raise ValueError("Não foi possível interpretar o JSON retornado pelo modelo.")


def classify_gemini_error(exc: Exception) -> str:
    """Classifica o tipo de erro da API do Gemini para decidir retry ou troca de modelo."""
    msg = str(exc).lower()
    if any(tok in msg for tok in ("401", "403", "api_key_invalid", "permission_denied", "unauthenticated", "invalid api key")):
        return "auth"
    if any(tok in msg for tok in ("404", "not_found", "no longer available", "not found for api version", "not supported for generatecontent")):
        return "not_found"
    if any(tok in msg for tok in ("503", "unavailable", "high demand", "overloaded", "500", "internal", "504", "deadline", "timeout", "temporarily")):
        return "transient_overload"
    if any(tok in msg for tok in ("429", "resource_exhausted", "quota", "rate limit")):
        return "rate_limit"
    return "other"


def discover_available_gemini_models(client: genai.Client) -> List[str]:
    """Consulta os modelos Gemini compatíveis com generateContent ativos na chave do usuário."""
    discovered: List[str] = []
    excluded_keywords = (
        "embedding",
        "imagen",
        "veo",
        "aqa",
        "tts",
        "audio",
        "robotics",
        "computer-use",
        "deep-research",
        "live",
        "bisect",
    )
    try:
        for m in client.models.list():
            raw_name = getattr(m, "name", "") or ""
            short_name = raw_name.replace("models/", "").strip()
            if not short_name.startswith("gemini-"):
                continue
            low = short_name.lower()
            if any(bad in low for bad in excluded_keywords):
                continue
            actions = getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None) or []
            if actions and not any("generatecontent" in str(a).lower() for a in actions):
                continue
            if short_name not in discovered:
                discovered.append(short_name)
    except Exception:
        return []

    def _model_rank(name: str) -> Tuple[int, str]:
        low = name.lower()
        if "flash" in low and "lite" not in low:
            return (0, name)
        if "flash-lite" in low or "lite" in low:
            return (1, name)
        if "pro" in low:
            return (2, name)
        return (3, name)

    discovered.sort(key=_model_rank)
    return discovered


def build_model_fallback_chain(
    primary_model: str,
    discovered_models: Optional[List[str]] = None,
    enable_fallback: bool = True,
) -> List[str]:
    """Monta a fila ordenada de modelos: principal primeiro, depois alternativas válidas."""
    primary_clean = primary_model.replace("models/", "").strip()
    if not enable_fallback:
        return [primary_clean]

    candidates: List[str] = [primary_clean]
    for m in (discovered_models or []):
        m_clean = m.replace("models/", "").strip()
        if m_clean and m_clean not in candidates:
            candidates.append(m_clean)
    for m in DEFAULT_MODELS:
        if m not in candidates:
            candidates.append(m)
    return candidates


def call_gemini_resilient(
    client: genai.Client,
    model_chain: List[str],
    contents: List[Any],
    system_instruction: str,
    temperature: float = 0.15,
    expect_json: bool = True,
    max_retries_per_model: int = 4,
    status_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[Any, str]:
    """
    Executa chamada ao Gemini com:
    - Pausas progressivas (backoff exponencial + jitter) para picos 503/429.
    - Troca automática para modelo alternativo em caso de 503 persistente, 429 ou 404.
    - Falha imediata com explicação clara para erro de chave (401/403).
    """
    backoff_schedule = [4.0, 9.0, 16.0, 25.0]
    attempt_errors: List[str] = []

    for model_idx, current_model in enumerate(model_chain):
        retries_for_this = max_retries_per_model if model_idx == 0 else min(3, max_retries_per_model)

        for attempt in range(retries_for_this):
            try:
                config_kwargs: Dict[str, Any] = {
                    "system_instruction": system_instruction,
                    "temperature": temperature,
                }
                if expect_json:
                    config_kwargs["response_mime_type"] = "application/json"

                response = client.models.generate_content(
                    model=current_model,
                    contents=contents,
                    config=types.GenerateContentConfig(**config_kwargs),
                )
                raw_text = response.text or ""
                if expect_json:
                    return parse_json_robust(raw_text), current_model
                return raw_text, current_model

            except Exception as exc:
                err_kind = classify_gemini_error(exc)
                attempt_errors.append(f"{current_model} (tentativa {attempt + 1}): {exc}")

                if err_kind == "auth":
                    raise RuntimeError(
                        "Chave da API do Gemini inválida ou sem permissão (401/403). "
                        "Confira sua GEMINI_API_KEY em Settings > Secrets ou na barra lateral."
                    ) from exc

                if err_kind == "not_found":
                    if status_callback:
                        status_callback(f"   Modelo `{current_model}` indisponível (404). Testando próximo modelo...")
                    break

                if err_kind in ("transient_overload", "rate_limit"):
                    has_more_retries = attempt < retries_for_this - 1
                    if has_more_retries:
                        base_wait = backoff_schedule[min(attempt, len(backoff_schedule) - 1)]
                        wait_s = base_wait + random.uniform(0.5, 2.0)
                        motivo = "alta demanda (503)" if err_kind == "transient_overload" else "limite temporário (429)"
                        if status_callback:
                            status_callback(
                                f"   Servidor do `{current_model}` com {motivo}. "
                                f"Aguardando {wait_s:.0f}s para tentar novamente ({attempt + 2}/{retries_for_this})..."
                            )
                        time.sleep(wait_s)
                        continue
                    else:
                        if model_idx < len(model_chain) - 1 and status_callback:
                            next_model = model_chain[model_idx + 1]
                            status_callback(
                                f"   `{current_model}` segue congestionado. Alternando automaticamente para `{next_model}`..."
                            )
                        break

                # Outros erros (ex.: JSON malformado pontual): tenta mais uma vez com pausa curta
                if attempt < min(2, retries_for_this - 1):
                    wait_s = 2.5 * (attempt + 1)
                    if status_callback:
                        status_callback(f"   Ajustando resposta do `{current_model}` (tentativa {attempt + 2})...")
                    time.sleep(wait_s)
                    continue
                break

    resumo_erro = attempt_errors[-1] if attempt_errors else "Erro desconhecido."
    raise RuntimeError(
        "Todos os modelos tentados estavam indisponíveis ou sobrecarregados no momento. "
        f"Último detalhe retornado pela API: {resumo_erro}"
    )


# =============================================================================
# PIPELINE CIENTÍFICO EM 3 CAMADAS (EXTRAÇÃO -> REDAÇÃO -> AUDITORIA)
# =============================================================================
def pass1_extract_raw_facts(
    client: genai.Client,
    model_chain: List[str],
    pdf_bytes: bytes,
    num_pages: int,
    status_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[Dict[str, Any], str]:
    """
    CAMADA 1: Extração visual literal de metadados, métricas numéricas, unidades exatas,
    condições experimentais e coordenadas das figuras diretamente do PDF original.
    """
    system_prompt = (
        "Você é um auditor científico de altíssima precisão. "
        "Leia VISUALMENTE o arquivo PDF anexado página por página. "
        "ATENÇÃO CRÍTICA A UNIDADES E PREFIXOS GREGOS: verifique visualmente cada símbolo "
        "(especialmente μ vs m, como μM vs mM, μL vs mL, μA vs mA, μm vs mm, °C, mV, nA, cP). "
        "NUNCA converta, arredonde ou altere unidades do artigo original. "
        "Distinga rigorosamente o que foi MEDIDO EXPERIMENTALMENTE do que foi apenas PROPOSTO ou citado da literatura. "
        "Responda EXCLUSIVAMENTE em JSON válido."
    )

    user_prompt = f"""Analise visualmente todas as {num_pages} páginas deste artigo científico em PDF e extraia um inventário factual rigoroso no formato JSON abaixo:

{{
  "metadados": {{
    "titulo_original": "Título exato do artigo",
    "autores": "Autores principais (ex.: Nicolò Dossi et al.)",
    "ano": "Ano de publicação (ex.: 2012)",
    "data_publicacao": "Data se disponível (ex.: 2011.11.10 ou 2012)",
    "periodico": "Nome do periódico",
    "doi": "DOI exato se constar no PDF, senão string vazia",
    "paginas": {num_pages}
  }},
  "metricas_brutas": [
    {{
      "parametro": "Nome do parâmetro (ex.: Limite de detecção, Faixa linear, Viscosidade, Potencial aplicado, Sensibilidade, Estabilidade, Equação de calibração)",
      "valor_exato": "Número exato conforme o PDF (ex.: 0.5, 2-200, 1.7, 52)",
      "unidade": "Unidade EXATA conforme o PDF (ex.: μM, μL, mV s⁻¹, cP, % RSD)",
      "contexto": "Qual material/analito/condição esse número se refere",
      "pagina": 1,
      "citacao_literal": "Trecho curto copiado literalmente do PDF comprovando o valor e a unidade",
      "tipo": "experimental | literatura | proposto"
    }}
  ],
  "reagentes_e_equipamentos": [
    {{
      "item": "Material, reagente, equipamento ou parâmetro experimental",
      "detalhes": "Concentração, pureza, marca, dimensão ou condição exata",
      "pagina": 2
    }}
  ],
  "mecanismos_e_limites": [
    {{
      "afirmacao": "Mecanismo físico-químico ou limitação",
      "status": "demonstrado_experimentalmente | proposto_pelos_autores",
      "pagina": 1
    }}
  ],
  "figuras": [
    {{
      "id": "Fig. 1",
      "pagina": 3,
      "legenda_original": "Legenda original completa da figura",
      "bbox_normalizado": [100, 80, 460, 520]
    }}
  ]
}}

REGRAS PARA `figuras`:
- Liste TODAS as figuras científicas reais do artigo (Fig. 1, Fig. 2, Fig. 3, etc.).
- `bbox_normalizado` deve ser `[ymin, xmin, ymax, xmax]` na escala inteira de 0 a 1000 relativa à página onde a figura aparece, enquadrando APENAS a imagem/gráfico/diagrama da figura (deixe a legenda de fora ou rente à borda inferior, sem cortar rótulos dos eixos).
- Se o artigo não tiver figuras, retorne lista vazia `[]`.

REGRAS PARA `metricas_brutas`:
- Extraia TODOS os números importantes do Abstract, Experimental, Resultados, Equações e Tabelas.
- Confira DUAS VEZES a letra grega μ (micro) versus m (mili) na imagem da página, pois extratores de texto costumam trocar μ por m."""

    pdf_part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
    return call_gemini_resilient(
        client=client,
        model_chain=model_chain,
        contents=[pdf_part, user_prompt],
        system_instruction=system_prompt,
        temperature=0.1,
        expect_json=True,
        status_callback=status_callback,
    )


def pass2_generate_didactic_note(
    client: genai.Client,
    model_chain: List[str],
    pdf_bytes: bytes,
    raw_facts: Dict[str, Any],
    mode: str,
    language: str,
    status_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[Dict[str, Any], str]:
    """
    CAMADA 2: Gera a leitura completa, estruturada e didática no padrão Readray,
    travada nos fatos brutos extraídos na Camada 1.
    """
    mode_instructions = {
        "Deep research (Completo e Didático)": (
            "Gere uma nota EXAUSTIVA, profunda e altamente didática cobrindo todas as seções do artigo "
            "(Resumo, Introdução, Seção Experimental/Metodologia, Resultados e Discussão, Conclusões). "
            "Explique o 'porquê' físico-químico e metodológico de cada escolha dos autores para que o leitor "
            "entenda o artigo inteiro sem perder nenhum detalhe experimental ou numérico relevante."
        ),
        "Pontos-chave (Executivo)": (
            "Gere uma nota clara, objetiva e didática focada na essência científica: problema resolvido, "
            "estratégia principal, parâmetros experimentais decisivos, resultados quantitativos centrais, "
            "limitações reais e conclusões sustentadas pelos dados."
        ),
        "Técnico / Metodologia": (
            "Gere uma nota com foco cirúrgico em reprodutibilidade experimental: reagentes, proporções, "
            "fabricação passo a passo, instrumentação, protocolos de medição, equações, tratamento de dados, "
            "controles e desempenho analítico completo."
        ),
    }

    system_prompt = (
        f"Você é um pesquisador sênior e excelente professor redigindo notas de estudo em {language}. "
        "Regras inegociáveis de fidelidade científica:\n"
        "1. NUNCA altere unidades ou ordens de grandeza presentes em `metricas_brutas` (ex.: se o artigo diz 0,5 μM, NUNCA escreva 0,5 mM).\n"
        "2. Separe explicitamente o que foi demonstrado experimentalmente do que é mecanismo proposto ou hipótese dos autores.\n"
        "3. Use caracteres Unicode limpos para fórmulas, unidades e símbolos (μM, μL, H₂SO₄, Co(II), mV s⁻¹, ±7%, °C, →, ΔG). "
        "NUNCA escreva código LaTeX bruto com cifrões ($...$) ou barras invertidas (\\mu, \\rightarrow).\n"
        "4. Todo ponto e subponto deve indicar a página exata do PDF (`pagina`: inteiro).\n"
        "5. Sempre que uma seção discutir uma figura do artigo (ex.: Fig. 1), vincule o `id` exato dela em `figuras_relacionadas`.\n"
        "6. Só apresente como fato confirmado aquilo que estiver diretamente sustentado pelo artigo.\n"
        "Responda EXCLUSIVAMENTE em JSON válido."
    )

    facts_json_str = json.dumps(raw_facts, ensure_ascii=False, indent=2)

    user_prompt = f"""Usando o PDF anexado e o inventário auditado de fatos abaixo, construa a nota estruturada completa em **{language}**.

Modo selecionado: **{mode}**
Diretriz do modo: {mode_instructions.get(mode, mode_instructions['Deep research (Completo e Didático)'])}

INVENTÁRIO FACTUAL EXTRAÍDO DO PDF (FONTE DE VERDADE PARA NÚMEROS, UNIDADES E FIGURAS):
{facts_json_str}

Retorne o JSON estritamente nesta estrutura:
{{
  "titulo": "Título claro do artigo (pode manter original ou traduzir preservando termos técnicos)",
  "subtitulo_autores": "Autores · Periódico · Ano",
  "data_exibicao": "Ano ou data",
  "doi": "DOI se houver",
  "em_um_relance": {{
    "core": "Essência do trabalho em 1 frase precisa",
    "gap": "Lacuna científica ou limitação anterior atacada",
    "approach": "Abordagem, materiais e arquitetura adotados",
    "result": "Resultados quantitativos principais com unidades EXATAS do artigo"
  }},
  "secoes": [
    {{
      "numero": "01",
      "titulo": "Resumo",
      "introducao_didatica": "Opcional: 1 parágrafo curto contextualizando didaticamente a seção",
      "subsecoes": [
        {{
          "codigo": "1.1",
          "titulo": "Título da subseção (pode ser string vazia se a seção não tiver subdivisões)",
          "nota_didatica": {{
            "titulo": "Opcional: destaque conceitual ou alerta metodológico (ou null)",
            "texto": "Explicação didática que ajuda a entender o mecanismo ou a interpretar os resultados"
          }},
          "itens": [
            {{
              "destaque": "Título curto em negrito do ponto principal",
              "texto": "Explicação completa e didática",
              "pagina": 1,
              "subitens": [
                {{
                  "texto": "Detalhe técnico, dado experimental, justificativa ou mecanismo",
                  "pagina": 1
                }}
              ]
            }}
          ],
          "equacoes": [
            "Equação ou reação química em Unicode limpo (se houver na subseção, senão lista vazia)"
          ],
          "figuras_relacionadas": [
            {{
              "id": "Fig. 1",
              "legenda_traduzida": "Legenda traduzida e fiel à figura original",
              "como_ler": "1 a 2 frases didáticas explicando o que observar nessa figura"
            }}
          ]
        }}
      ]
    }}
  ],
  "limites_e_escopo": "Parágrafo objetivo indicando o que o artigo realmente prova, em que condições foi validado e o que NÃO fica demonstrado (ex.: analito-modelo, durabilidade limitada, ausência de teste em escala real).",
  "perguntas_sugeridas": [
    "Pergunta aprofundada 1 sobre metodologia ou mecanismo",
    "Pergunta aprofundada 2 sobre resultados ou limitações",
    "Pergunta aprofundada 3 sobre aplicabilidade prática"
  ]
}}"""

    pdf_part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
    return call_gemini_resilient(
        client=client,
        model_chain=model_chain,
        contents=[pdf_part, user_prompt],
        system_instruction=system_prompt,
        temperature=0.2,
        expect_json=True,
        status_callback=status_callback,
    )


# =============================================================================
# CAMADA 3: AUDITORIA AUTOMÁTICA DE NÚMEROS E UNIDADES (PYTHON + REVISOR)
# =============================================================================
UNIT_FAMILIES = [
    ("molar", ["nM", "μM", "uM", "mM", "M"]),
    ("vol", ["nL", "μL", "uL", "mL", "L"]),
    ("curr", ["pA", "nA", "μA", "uA", "mA", "A"]),
    ("volt", ["μV", "uV", "mV", "V"]),
    ("len", ["nm", "μm", "um", "mm", "cm"]),
]


def _normalize_num_str(val: str) -> str:
    return val.replace(",", ".").replace("–", "-").replace("−", "-").strip()


def _extract_number_unit_pairs(text: str) -> List[Tuple[str, str]]:
    pattern = re.compile(
        r"(\d+(?:[.,]\d+)?(?:\s*[-–—]\s*\d+(?:[.,]\d+)?)?)\s*(μM|uM|mM|nM|μL|uL|mL|μA|uA|mA|nA|pA|mV|μm|um|mm|cm|nm)\b"
    )
    return [(_normalize_num_str(m.group(1)), m.group(2).replace("u", "μ")) for m in pattern.finditer(text)]


def flatten_note_text(note_data: Dict[str, Any]) -> str:
    """Concatena todo o texto visível da nota para inspeção automatizada."""
    parts: List[str] = []
    glance = note_data.get("em_um_relance") or {}
    for k in ("core", "gap", "approach", "result"):
        if glance.get(k):
            parts.append(str(glance[k]))
    for sec in note_data.get("secoes") or []:
        parts.append(str(sec.get("introducao_didatica") or ""))
        for sub in sec.get("subsecoes") or []:
            nd = sub.get("nota_didatica") or {}
            if isinstance(nd, dict):
                parts.append(str(nd.get("texto") or ""))
            for it in sub.get("itens") or []:
                parts.append(str(it.get("destaque") or ""))
                parts.append(str(it.get("texto") or ""))
                for sub_it in it.get("subitens") or []:
                    parts.append(str(sub_it.get("texto") or ""))
            for eq in sub.get("equacoes") or []:
                parts.append(str(eq))
            for fig in sub.get("figuras_relacionadas") or []:
                parts.append(str(fig.get("legenda_traduzida") or ""))
                parts.append(str(fig.get("como_ler") or ""))
    parts.append(str(note_data.get("limites_e_escopo") or ""))
    return "\n".join(parts)


def detect_unit_discrepancies(
    note_data: Dict[str, Any],
    raw_facts: Dict[str, Any],
    pages_text: List[Dict[str, Any]],
) -> List[str]:
    """
    Auditoria determinística em Python: compara pares (número, unidade) da nota
    contra os fatos brutos extraídos visualmente e o texto das páginas do PDF,
    capturando especificamente trocas de ordem de grandeza (ex.: μM -> mM).
    """
    discrepancies: List[str] = []
    note_text = flatten_note_text(note_data)
    note_pairs = _extract_number_unit_pairs(note_text)

    raw_num_units: Dict[str, set] = {}
    for m in raw_facts.get("metricas_brutas") or []:
        val = _normalize_num_str(str(m.get("valor_exato") or ""))
        unit = str(m.get("unidade") or "").strip().replace("u", "μ")
        if val and unit:
            raw_num_units.setdefault(val, set()).add(unit)
        for n, u in _extract_number_unit_pairs(str(m.get("citacao_literal") or "")):
            raw_num_units.setdefault(n, set()).add(u)

    full_pdf_text = "\n".join(p["text"] for p in pages_text)
    pdf_pairs = set(_extract_number_unit_pairs(full_pdf_text))

    family_lookup: Dict[str, str] = {}
    for fam_name, units in UNIT_FAMILIES:
        for u in units:
            family_lookup[u.replace("u", "μ")] = fam_name

    seen_alerts = set()
    for num, note_unit in note_pairs:
        norm_unit = note_unit.replace("u", "μ")
        fam = family_lookup.get(norm_unit)
        if not fam:
            continue

        expected_units = raw_num_units.get(num, set())
        if expected_units:
            same_fam_expected = [u for u in expected_units if family_lookup.get(u) == fam]
            if same_fam_expected and norm_unit not in same_fam_expected:
                alert = (
                    f"Divergência de unidade detectada para o valor '{num}': "
                    f"a nota usou '{norm_unit}', mas o artigo original registra {sorted(set(same_fam_expected))}."
                )
                if alert not in seen_alerts:
                    seen_alerts.add(alert)
                    discrepancies.append(alert)
        else:
            if (num, norm_unit) not in pdf_pairs:
                for raw_n, raw_u_set in raw_num_units.items():
                    if raw_n == num:
                        continue
                    if num in raw_n.split("-"):
                        same_fam = [u for u in raw_u_set if family_lookup.get(u) == fam]
                        if same_fam and norm_unit not in same_fam:
                            alert = (
                                f"Possível divergência de prefixo para '{num}': "
                                f"nota usou '{norm_unit}', enquanto a faixa '{raw_n}' no artigo usa {sorted(set(same_fam))}."
                            )
                            if alert not in seen_alerts:
                                seen_alerts.add(alert)
                                discrepancies.append(alert)

    if re.search(r"\\(mu|rightarrow|Delta|alpha|beta|pm)\b", note_text) or re.search(r"\$[^$]{1,40}\$", note_text):
        discrepancies.append(
            "Foram detectados trechos com código LaTeX bruto ($...$ ou comandos com barra invertida). "
            "Converta todos para Unicode limpo (ex.: μM, →, Δ, ±)."
        )

    return discrepancies


def pass3_audit_and_fix_note(
    client: genai.Client,
    model_chain: List[str],
    pdf_bytes: bytes,
    raw_facts: Dict[str, Any],
    draft_note: Dict[str, Any],
    python_alerts: List[str],
    status_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[Dict[str, Any], Dict[str, Any], str]:
    """
    CAMADA 3: Revisão científica independente silenciosa.
    Cruza a nota rascunho contra o PDF visual original, os fatos brutos e os alertas do Python,
    corrigindo silenciosamente qualquer erro numérico, unidade, exagero causal ou código LaTeX.
    """
    system_prompt = (
        "Você é um revisor científico independente (auditor de pares). "
        "Sua função é conferir rigorosamente a nota rascunho comparando-a com o PDF original e com os fatos brutos.\n"
        "Verifique obrigatoriamente:\n"
        "1. Todos os valores numéricos e UNIDADES (especialmente μM vs mM, μL vs mL, mV vs V, nA vs μA).\n"
        "2. Se cada conclusão é sustentada pelos dados experimentais e não exagera o escopo do artigo.\n"
        "3. Se mecanismos propostos pelos autores estão claramente diferenciados de resultados medidos.\n"
        "4. Se há código LaTeX bruto ($...$, \\mu, etc.) — substitua tudo por Unicode limpo.\n"
        "5. Resolva 100% dos alertas listados pelo auditor automatizado em Python.\n"
        "Retorne o JSON final corrigido mantendo EXATAMENTE o mesmo esquema da nota rascunho, "
        "dentro de um objeto com duas chaves: `nota_final` e `relatorio_auditoria`."
    )

    alerts_block = (
        "\n".join(f"- {a}" for a in python_alerts)
        if python_alerts
        else "Nenhum alerta automático de unidade/LaTeX disparado pelo verificador Python. Faça a conferência completa de fidelidade científica."
    )

    user_prompt = f"""AUDITE E CORRIJA A NOTA ABAIXO COMPARANDO DIRETAMENTE COM O PDF ORIGINAL ANEXADO.

ALERTAS DO AUDITOR AUTOMATIZADO EM PYTHON:
{alerts_block}

FATOS BRUTOS VERIFICADOS (CAMADA 1):
{json.dumps(raw_facts.get('metricas_brutas', []), ensure_ascii=False, indent=2)}

NOTA RASCUNHO (CAMADA 2):
{json.dumps(draft_note, ensure_ascii=False, indent=2)}

Retorne EXCLUSIVAMENTE este JSON:
{{
  "nota_final": {{ ...exatamente a mesma estrutura da nota rascunho, já 100% corrigida... }},
  "relatorio_auditoria": {{
    "metricas_verificadas": 0,
    "correcoes_aplicadas": [
      "Descrição objetiva de cada correção feita (ou lista vazia se tudo já estava exato)"
    ],
    "status": "verificado"
  }}
}}"""

    pdf_part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
    result, used_model = call_gemini_resilient(
        client=client,
        model_chain=model_chain,
        contents=[pdf_part, user_prompt],
        system_instruction=system_prompt,
        temperature=0.1,
        expect_json=True,
        status_callback=status_callback,
    )

    final_note = result.get("nota_final")
    audit_report = result.get("relatorio_auditoria") or {"correcoes_aplicadas": [], "status": "verificado"}
    if not isinstance(final_note, dict) or not final_note.get("secoes"):
        return draft_note, audit_report, used_model
    return final_note, audit_report, used_model


# =============================================================================
# EXPORTAÇÃO PROFISSIONAL: WORD (.DOCX) E MARKDOWN (.MD)
# =============================================================================
def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_table_borders(table, color: str = "D6D3C8") -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def build_word_docx(
    note: Dict[str, Any],
    figures_map: Dict[str, Dict[str, Any]],
) -> bytes:
    """
    Gera documento Word (.docx) com formatação editorial limpa:
    Times New Roman 12pt, espaçamento 1,5, sem capa, com figuras originais embutidas.
    """
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    normal_style.font.color.rgb = RGBColor(0x18, 0x18, 0x1B)
    normal_style.paragraph_format.line_spacing = 1.5
    normal_style.paragraph_format.space_after = Pt(6)

    def add_styled_p(
        text: str = "",
        bold: bool = False,
        italic: bool = False,
        size: int = 12,
        color: Tuple[int, int, int] = (0x18, 0x18, 0x1B),
        space_before: float = 0,
        space_after: float = 6,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        left_indent_cm: float = 0.0,
    ):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        if left_indent_cm > 0:
            p.paragraph_format.left_indent = Cm(left_indent_cm)
        if text:
            run = p.add_run(text)
            run.font.name = "Times New Roman"
            run.font.size = Pt(size)
            run.bold = bold
            run.italic = italic
            run.font.color.rgb = RGBColor(*color)
        return p

    add_styled_p(
        note.get("titulo", "Nota Científica"),
        bold=True,
        size=16,
        space_after=4,
    )
    meta_parts = [p for p in [note.get("subtitulo_autores"), note.get("doi")] if p]
    if meta_parts:
        add_styled_p(
            " · ".join(meta_parts),
            italic=True,
            size=11,
            color=(0x52, 0x52, 0x5B),
            space_after=12,
        )

    glance = note.get("em_um_relance") or {}
    if glance:
        add_styled_p("Em um relance", bold=True, size=13, space_before=4, space_after=6)
        table = doc.add_table(rows=4, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders(table)
        labels = [
            ("Core", glance.get("core", "")),
            ("Gap", glance.get("gap", "")),
            ("Approach", glance.get("approach", "")),
            ("Result", glance.get("result", "")),
        ]
        for idx, (lbl, val) in enumerate(labels):
            row = table.rows[idx]
            c0, c1 = row.cells[0], row.cells[1]
            c0.width = Cm(3.2)
            c1.width = Cm(12.8)
            _set_cell_shading(c0, "F4F2EB")
            p0 = c0.paragraphs[0]
            p0.paragraph_format.line_spacing = 1.35
            r0 = p0.add_run(lbl)
            r0.font.name = "Times New Roman"
            r0.font.size = Pt(11.5)
            r0.bold = True

            p1 = c1.paragraphs[0]
            p1.paragraph_format.line_spacing = 1.35
            r1 = p1.add_run(str(val))
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(11.5)

        add_styled_p("", space_after=6)

    rendered_figs_in_doc = set()
    for sec in note.get("secoes") or []:
        sec_title = f"{sec.get('numero', '')}. {sec.get('titulo', '')}".strip(". ")
        add_styled_p(sec_title, bold=True, size=14, space_before=12, space_after=6)

        if sec.get("introducao_didatica"):
            add_styled_p(str(sec["introducao_didatica"]), size=12, space_after=6)

        for sub in sec.get("subsecoes") or []:
            sub_code = str(sub.get("codigo") or "").strip()
            sub_title = str(sub.get("titulo") or "").strip()
            if sub_title:
                full_sub = f"{sub_code} {sub_title}".strip()
                add_styled_p(full_sub, bold=True, size=12.5, space_before=8, space_after=4)

            nd = sub.get("nota_didatica")
            if isinstance(nd, dict) and nd.get("texto"):
                p_nd = add_styled_p("", left_indent_cm=0.6, space_before=2, space_after=6)
                r_lbl = p_nd.add_run(f"{nd.get('titulo') or 'Nota didática'}: ")
                r_lbl.font.name = "Times New Roman"
                r_lbl.font.size = Pt(11.5)
                r_lbl.bold = True
                r_txt = p_nd.add_run(str(nd.get("texto")))
                r_txt.font.name = "Times New Roman"
                r_txt.font.size = Pt(11.5)
                r_txt.italic = True

            for idx_item, item in enumerate(sub.get("itens") or [], start=1):
                p_it = add_styled_p("", space_after=4)
                r_num = p_it.add_run(f"{idx_item}. ")
                r_num.font.name = "Times New Roman"
                r_num.font.size = Pt(12)
                r_num.bold = True

                destaque = str(item.get("destaque") or "").strip()
                if destaque:
                    r_d = p_it.add_run(f"{destaque}: ")
                    r_d.font.name = "Times New Roman"
                    r_d.font.size = Pt(12)
                    r_d.bold = True

                r_t = p_it.add_run(str(item.get("texto") or ""))
                r_t.font.name = "Times New Roman"
                r_t.font.size = Pt(12)

                if item.get("pagina"):
                    r_p = p_it.add_run(f" (p. {item['pagina']})")
                    r_p.font.name = "Times New Roman"
                    r_p.font.size = Pt(10.5)
                    r_p.font.color.rgb = RGBColor(0x64, 0x64, 0x6E)

                for sub_idx, sub_it in enumerate(item.get("subitens") or [], start=1):
                    letter = chr(96 + ((sub_idx - 1) % 26) + 1)
                    p_si = add_styled_p("", left_indent_cm=0.85, space_after=3)
                    r_l = p_si.add_run(f"{letter}) ")
                    r_l.font.name = "Times New Roman"
                    r_l.font.size = Pt(11.5)
                    r_l.bold = True

                    r_st = p_si.add_run(str(sub_it.get("texto") or ""))
                    r_st.font.name = "Times New Roman"
                    r_st.font.size = Pt(11.5)

                    if sub_it.get("pagina"):
                        r_sp = p_si.add_run(f" (p. {sub_it['pagina']})")
                        r_sp.font.name = "Times New Roman"
                        r_sp.font.size = Pt(10)
                        r_sp.font.color.rgb = RGBColor(0x64, 0x64, 0x6E)

            for eq in sub.get("equacoes") or []:
                add_styled_p(str(eq), italic=True, size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=6)

            for fig_ref in sub.get("figuras_relacionadas") or []:
                fid = str(fig_ref.get("id") or "").strip()
                fig_asset = figures_map.get(fid)
                if fig_asset and fig_asset.get("png_bytes"):
                    rendered_figs_in_doc.add(fid)
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(6)
                    p_img.paragraph_format.space_after = Pt(4)
                    run_img = p_img.add_run()
                    run_img.add_picture(io.BytesIO(fig_asset["png_bytes"]), width=Inches(5.6))

                    cap = fig_ref.get("legenda_traduzida") or fig_asset.get("legenda") or fid
                    add_styled_p(
                        f"{fid}. {cap}",
                        italic=True,
                        size=10.5,
                        color=(0x4B, 0x4B, 0x52),
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        space_after=4,
                    )
                    if fig_ref.get("como_ler"):
                        add_styled_p(
                            f"Como interpretar: {fig_ref['como_ler']}",
                            size=11,
                            color=(0x30, 0x30, 0x36),
                            space_after=8,
                        )

    remaining_figs = [f for fid, f in figures_map.items() if fid not in rendered_figs_in_doc]
    if remaining_figs:
        add_styled_p("Figuras adicionais do artigo", bold=True, size=13, space_before=10, space_after=6)
        for fig_asset in remaining_figs:
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(io.BytesIO(fig_asset["png_bytes"]), width=Inches(5.5))
            add_styled_p(
                f"{fig_asset['id']} (p. {fig_asset['pagina']}). {fig_asset.get('legenda_original', '')}",
                italic=True,
                size=10.5,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                space_after=8,
            )

    if note.get("limites_e_escopo"):
        add_styled_p("Escopo experimental e limitações", bold=True, size=13, space_before=10, space_after=4)
        add_styled_p(str(note["limites_e_escopo"]), size=12, space_after=8)

    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()


def build_markdown_export(note: Dict[str, Any]) -> str:
    """Gera exportação limpa em Markdown."""
    lines: List[str] = [f"# {note.get('titulo', 'Nota Científica')}", ""]
    if note.get("subtitulo_autores"):
        lines.append(f"*{note['subtitulo_autores']}*" + (f" · DOI: `{note['doi']}`" if note.get("doi") else ""))
        lines.append("")

    glance = note.get("em_um_relance") or {}
    if glance:
        lines.append("## Em um relance")
        lines.append(f"- **Core:** {glance.get('core', '')}")
        lines.append(f"- **Gap:** {glance.get('gap', '')}")
        lines.append(f"- **Approach:** {glance.get('approach', '')}")
        lines.append(f"- **Result:** {glance.get('result', '')}")
        lines.append("")

    for sec in note.get("secoes") or []:
        lines.append(f"## {sec.get('numero', '')}. {sec.get('titulo', '')}")
        if sec.get("introducao_didatica"):
            lines.append(str(sec["introducao_didatica"]))
        lines.append("")
        for sub in sec.get("subsecoes") or []:
            if sub.get("titulo"):
                lines.append(f"### {sub.get('codigo', '')} {sub.get('titulo', '')}".strip())
            nd = sub.get("nota_didatica")
            if isinstance(nd, dict) and nd.get("texto"):
                lines.append(f"> **{nd.get('titulo') or 'Nota didática'}:** {nd['texto']}")
                lines.append("")
            for idx, item in enumerate(sub.get("itens") or [], start=1):
                dest = f"**{item['destaque']}:** " if item.get("destaque") else ""
                pg = f" *(p. {item['pagina']})*" if item.get("pagina") else ""
                lines.append(f"{idx}. {dest}{item.get('texto', '')}{pg}")
                for sub_it in item.get("subitens") or []:
                    spg = f" *(p. {sub_it['pagina']})*" if sub_it.get("pagina") else ""
                    lines.append(f"   - {sub_it.get('texto', '')}{spg}")
            for eq in sub.get("equacoes") or []:
                lines.append(f"\n`{eq}`\n")
            lines.append("")

    if note.get("limites_e_escopo"):
        lines.append("## Escopo experimental e limitações")
        lines.append(str(note["limites_e_escopo"]))

    return "\n".join(lines)


# =============================================================================
# ESTADO DA SESSÃO
# =============================================================================
def init_session_state() -> None:
    defaults = {
        "analysis_result": None,
        "raw_facts": None,
        "audit_report": None,
        "figures_map": {},
        "pages_text": [],
        "pdf_bytes": None,
        "pdf_filename": "",
        "chat_history": [],
        "selected_pdf_page": 1,
        "discovered_models": [],
        "last_used_model": "",
        "audit_warning": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_session_state()


def get_api_key(manual_key: str) -> str:
    """Prioriza chave segura em st.secrets (Streamlit Cloud) ou variável de ambiente."""
    if manual_key.strip():
        return manual_key.strip()
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "")
        if secret_key:
            return str(secret_key).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


# =============================================================================
# BARRA LATERAL (CONFIGURAÇÕES E CONTROLES)
# =============================================================================
with st.sidebar:
    st.markdown("### 📄 ReadRay Científico")
    st.caption("Etapa 1 · Leitura visual + Auditoria de precisão + Figuras originais")
    st.markdown("---")

    has_secret = False
    try:
        has_secret = bool(st.secrets.get("GEMINI_API_KEY", ""))
    except Exception:
        has_secret = False

    if has_secret:
        st.success("Chave da IA configurada com segurança nos Secrets.", icon="🔒")
        manual_api_key = ""
    else:
        manual_api_key = st.text_input(
            "Chave da API do Gemini (Google AI Studio)",
            type="password",
            placeholder="AIza...",
            help="No Streamlit Cloud, salve como GEMINI_API_KEY em Settings > Secrets para não precisar digitar.",
        )

    api_key = get_api_key(manual_api_key)

    st.markdown("#### Configurações da Leitura")
    selected_mode = st.selectbox(
        "Estilo da nota",
        [
            "Deep research (Completo e Didático)",
            "Pontos-chave (Executivo)",
            "Técnico / Metodologia",
        ],
        index=0,
    )

    selected_language = st.selectbox(
        "Idioma de saída",
        ["Português", "English", "Español"],
        index=0,
    )

    model_options: List[str] = []
    for m in (st.session_state["discovered_models"] + DEFAULT_MODELS):
        if m not in model_options:
            model_options.append(m)

    selected_model = st.selectbox(
        "Modelo Gemini principal",
        model_options,
        index=0,
        help="Se o modelo principal sofrer pico de demanda (503), o app aguarda e alterna automaticamente para um modelo reserva.",
    )

    auto_fallback_opt = st.checkbox(
        "Troca automática de modelo em pico 503/429",
        value=True,
        help="Mantém o processamento rodando usando modelos alternativos disponíveis na sua chave se o principal estiver congestionado.",
    )

    if st.button("🔍 Detectar modelos da minha chave", use_container_width=True):
        if not api_key:
            st.warning("Informe sua chave da API primeiro.")
        else:
            with st.spinner("Consultando modelos ativos na sua chave..."):
                try:
                    tmp_client = genai.Client(api_key=api_key)
                    found = discover_available_gemini_models(tmp_client)
                    if found:
                        st.session_state["discovered_models"] = found
                        st.success(f"{len(found)} modelo(s) detectado(s)!")
                        st.rerun()
                    else:
                        st.info("Mantida a lista padrão de modelos.")
                except Exception as exc:
                    st.error(f"Não foi possível listar modelos: {exc}")

    extract_figures_opt = st.checkbox("Extrair figuras originais do PDF", value=True)
    run_audit_opt = st.checkbox("Auditoria científica silenciosa (3 camadas)", value=True)

    st.markdown("---")
    if st.session_state["analysis_result"] is not None:
        st.markdown("#### Navegação da Nota")
        for sec in st.session_state["analysis_result"].get("secoes") or []:
            st.markdown(f"**{sec.get('numero', '')}** · {sec.get('titulo', '')}")
        st.markdown("---")
        if st.button("＋ Analisar outro PDF", use_container_width=True):
            for key in (
                "analysis_result",
                "raw_facts",
                "audit_report",
                "figures_map",
                "pages_text",
                "pdf_bytes",
                "pdf_filename",
                "chat_history",
                "last_used_model",
                "audit_warning",
            ):
                if key == "figures_map":
                    st.session_state[key] = {}
                elif key in ("pages_text", "chat_history"):
                    st.session_state[key] = []
                elif key in ("pdf_filename", "last_used_model", "audit_warning"):
                    st.session_state[key] = ""
                else:
                    st.session_state[key] = None
            st.session_state["selected_pdf_page"] = 1
            st.rerun()


# =============================================================================
# ÁREA PRINCIPAL: UPLOAD OU LEITURA DA NOTA
# =============================================================================
if st.session_state["analysis_result"] is None:
    st.markdown(
        """
        <div class="empty-hero">
            <h2>Leitura científica auditada de PDFs</h2>
            <p>
                Envie um artigo em PDF. O motor faz leitura visual direta das páginas,
                extrai figuras originais em alta resolução e audita automaticamente
                números, unidades (como μM vs. mM) e escopo experimental antes de exibir a nota.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("<br>", unsafe_allow_html=True)
    uploaded_file = st.file_uploader(
        "Arraste ou selecione seu artigo em PDF (até 20 MB)",
        type=["pdf"],
        accept_multiple_files=False,
    )

    if uploaded_file is not None:
        pdf_bytes = uploaded_file.read()
        size_mb = len(pdf_bytes) / (1024 * 1024)
        pages_preview = extract_pdf_pages_text(pdf_bytes)
        st.info(f"Arquivo pronto: **{uploaded_file.name}** · {len(pages_preview)} páginas · {size_mb:.2f} MB")

        if size_mb > 20:
            st.error("O arquivo excede 20 MB. Comprima o PDF antes de enviar.")
        else:
            if st.button("Gerar Nota Científica Auditada", type="primary", use_container_width=True):
                if not api_key:
                    st.error("Informe sua chave da API do Gemini na barra lateral (ou configure GEMINI_API_KEY nos Secrets).")
                else:
                    client = genai.Client(api_key=api_key)
                    with st.status("Processando artigo com auditoria em 3 camadas...", expanded=True) as status:
                        try:
                            st.write("1/4 · Lendo texto e estrutura das páginas do PDF...")
                            pages_text = pages_preview
                            num_pages = len(pages_text)

                            # Descobre modelos disponíveis na chave automaticamente uma vez por sessão
                            if auto_fallback_opt and not st.session_state["discovered_models"]:
                                found_models = discover_available_gemini_models(client)
                                if found_models:
                                    st.session_state["discovered_models"] = found_models

                            model_chain = build_model_fallback_chain(
                                primary_model=selected_model,
                                discovered_models=st.session_state["discovered_models"],
                                enable_fallback=auto_fallback_opt,
                            )

                            st.write("2/4 · Extraindo métricas literais, unidades exatas e posições das figuras (leitura visual)...")
                            raw_facts, model_p1 = pass1_extract_raw_facts(
                                client=client,
                                model_chain=model_chain,
                                pdf_bytes=pdf_bytes,
                                num_pages=num_pages,
                                status_callback=st.write,
                            )

                            # Reordena a cadeia priorizando o modelo que acabou de responder sem congestionamento
                            active_chain = build_model_fallback_chain(
                                primary_model=model_p1,
                                discovered_models=st.session_state["discovered_models"],
                                enable_fallback=auto_fallback_opt,
                            )

                            figures_map: Dict[str, Dict[str, Any]] = {}
                            if extract_figures_opt and raw_facts.get("figuras"):
                                st.write(f"   Recortando {len(raw_facts['figuras'])} figura(s) original(is) em alta resolução...")
                                figures_map = crop_figures_from_pdf(pdf_bytes, raw_facts["figuras"])

                            time.sleep(1.5)
                            st.write("3/4 · Redigindo leitura didática completa vinculada às páginas originais...")
                            draft_note, model_p2 = pass2_generate_didactic_note(
                                client=client,
                                model_chain=active_chain,
                                pdf_bytes=pdf_bytes,
                                raw_facts=raw_facts,
                                mode=selected_mode,
                                language=selected_language,
                                status_callback=st.write,
                            )

                            active_chain = build_model_fallback_chain(
                                primary_model=model_p2,
                                discovered_models=st.session_state["discovered_models"],
                                enable_fallback=auto_fallback_opt,
                            )

                            audit_report = {"correcoes_aplicadas": [], "status": "desativada"}
                            final_note = draft_note
                            audit_warning = ""
                            last_model = model_p2

                            if run_audit_opt:
                                time.sleep(1.5)
                                st.write("4/4 · Executando conferência silenciosa de números, unidades e fidelidade...")
                                py_alerts = detect_unit_discrepancies(draft_note, raw_facts, pages_text)
                                try:
                                    final_note, audit_report, model_p3 = pass3_audit_and_fix_note(
                                        client=client,
                                        model_chain=active_chain,
                                        pdf_bytes=pdf_bytes,
                                        raw_facts=raw_facts,
                                        draft_note=draft_note,
                                        python_alerts=py_alerts,
                                        status_callback=st.write,
                                    )
                                    last_model = model_p3
                                except Exception as audit_exc:
                                    # Preserva a nota gerada na etapa 3 se apenas a revisão final sofrer 503
                                    audit_report = {
                                        "correcoes_aplicadas": py_alerts,
                                        "status": "parcial_python",
                                    }
                                    audit_warning = (
                                        "A nota foi concluída com os fatos literais extraídos, mas a 3ª revisão "
                                        f"sofreu instabilidade temporária da API ({audit_exc})."
                                    )

                            st.session_state["analysis_result"] = final_note
                            st.session_state["raw_facts"] = raw_facts
                            st.session_state["audit_report"] = audit_report
                            st.session_state["figures_map"] = figures_map
                            st.session_state["pages_text"] = pages_text
                            st.session_state["pdf_bytes"] = pdf_bytes
                            st.session_state["pdf_filename"] = uploaded_file.name
                            st.session_state["chat_history"] = []
                            st.session_state["selected_pdf_page"] = 1
                            st.session_state["last_used_model"] = last_model
                            st.session_state["audit_warning"] = audit_warning

                            status.update(label="Nota pronta!", state="complete", expanded=False)
                            st.rerun()
                        except Exception as exc:
                            status.update(label="Erro no processamento", state="error", expanded=True)
                            st.error(f"Não foi possível concluir a análise: {exc}")

else:
    note = st.session_state["analysis_result"]
    figures_map = st.session_state["figures_map"]
    pages_text = st.session_state["pages_text"]
    pdf_bytes = st.session_state["pdf_bytes"]
    raw_facts = st.session_state["raw_facts"] or {}
    base_name = os.path.splitext(st.session_state["pdf_filename"] or "nota_cientifica")[0]

    if st.session_state.get("audit_warning"):
        st.warning(st.session_state["audit_warning"])

    top_col1, top_col2, top_col3 = st.columns([5, 1.8, 1.8])
    with top_col1:
        used_lbl = f" · Modelo usado: `{st.session_state['last_used_model']}`" if st.session_state.get("last_used_model") else ""
        st.caption(f"Arquivo analisado: {st.session_state['pdf_filename']}{used_lbl}")
    with top_col2:
        docx_bytes = build_word_docx(note, figures_map)
        st.download_button(
            label="⬇ Baixar Word (.docx)",
            data=docx_bytes,
            file_name=f"{base_name}_ReadRay.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with top_col3:
        md_str = build_markdown_export(note)
        st.download_button(
            label="⬇ Markdown (.md)",
            data=md_str.encode("utf-8"),
            file_name=f"{base_name}_ReadRay.md",
            mime="text/markdown",
            use_container_width=True,
        )

    tab_nota, tab_original, tab_chat = st.tabs(
        ["📖 Nota Estruturada", "📄 Artigo Original (Página por Página)", "💬 Perguntar ao Artigo"]
    )

    # -------------------------------------------------------------------------
    # ABA 1: NOTA ESTRUTURADA ESTILO EDITORIAL
    # -------------------------------------------------------------------------
    with tab_nota:
        st.markdown(f'<div class="editorial-title">{note.get("titulo", "")}</div>', unsafe_allow_html=True)

        pills_html = []
        if note.get("subtitulo_autores"):
            pills_html.append(f'<span class="meta-pill">{note["subtitulo_autores"]}</span>')
        if pages_text:
            pills_html.append(f'<span class="meta-pill">{len(pages_text)} páginas</span>')
        if note.get("doi"):
            pills_html.append(f'<span class="meta-pill">DOI: {note["doi"]}</span>')
        if figures_map:
            pills_html.append(f'<span class="meta-pill">{len(figures_map)} figura(s) extraída(s)</span>')
        st.markdown(f'<div class="editorial-meta">{"".join(pills_html)}</div>', unsafe_allow_html=True)

        glance = note.get("em_um_relance") or {}
        if glance:
            st.markdown(
                f"""
                <div class="glance-card">
                    <div class="glance-title">Em um relance</div>
                    <div class="glance-row"><div class="glance-label">Core</div><div class="glance-val">{glance.get("core", "")}</div></div>
                    <div class="glance-row"><div class="glance-label">Gap</div><div class="glance-val">{glance.get("gap", "")}</div></div>
                    <div class="glance-row"><div class="glance-label">Approach</div><div class="glance-val">{glance.get("approach", "")}</div></div>
                    <div class="glance-row"><div class="glance-label">Result</div><div class="glance-val">{glance.get("result", "")}</div></div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        displayed_figures = set()
        for sec in note.get("secoes") or []:
            st.markdown('<hr class="divider-editorial">', unsafe_allow_html=True)
            num_badge = str(sec.get("numero") or "").strip()
            if num_badge:
                st.markdown(f'<span class="section-badge">{num_badge}</span>', unsafe_allow_html=True)
            st.markdown(f'<div class="section-heading">{sec.get("titulo", "")}</div>', unsafe_allow_html=True)

            if sec.get("introducao_didatica"):
                st.markdown(f'<div class="item-block">{sec["introducao_didatica"]}</div>', unsafe_allow_html=True)

            for sub in sec.get("subsecoes") or []:
                sub_title = str(sub.get("titulo") or "").strip()
                sub_code = str(sub.get("codigo") or "").strip()
                if sub_title:
                    st.markdown(
                        f'<div class="subsection-heading">{(sub_code + " " + sub_title).strip()}</div>',
                        unsafe_allow_html=True,
                    )

                nd = sub.get("nota_didatica")
                if isinstance(nd, dict) and nd.get("texto"):
                    st.markdown(
                        f"""
                        <div class="callout-box">
                            <div class="callout-title">💡 {nd.get("titulo") or "Nota didática"}</div>
                            <div>{nd.get("texto")}</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                for idx_i, item in enumerate(sub.get("itens") or [], start=1):
                    dest = f"<strong>{item['destaque']}:</strong> " if item.get("destaque") else ""
                    pg_tag = f'<span class="page-tag">p.{item["pagina"]}</span>' if item.get("pagina") else ""
                    html_parts = [
                        f'<div class="item-block"><strong>{idx_i}.</strong> {dest}{item.get("texto", "")}{pg_tag}'
                    ]
                    subitens = item.get("subitens") or []
                    if subitens:
                        html_parts.append('<div class="subitem-list">')
                        for s_idx, sub_it in enumerate(subitens, start=1):
                            letter = chr(96 + ((s_idx - 1) % 26) + 1)
                            spg = f'<span class="page-tag">p.{sub_it["pagina"]}</span>' if sub_it.get("pagina") else ""
                            html_parts.append(
                                f'<div class="subitem-line"><strong>{letter}.</strong> {sub_it.get("texto", "")}{spg}</div>'
                            )
                        html_parts.append("</div>")
                    html_parts.append("</div>")
                    st.markdown("".join(html_parts), unsafe_allow_html=True)

                for eq in sub.get("equacoes") or []:
                    st.markdown(f'<div class="equation-box">{eq}</div>', unsafe_allow_html=True)

                for fig_ref in sub.get("figuras_relacionadas") or []:
                    fid = str(fig_ref.get("id") or "").strip()
                    fig_asset = figures_map.get(fid)
                    if fig_asset and fig_asset.get("png_bytes"):
                        displayed_figures.add(fid)
                        with st.container():
                            st.image(fig_asset["png_bytes"], use_container_width=True)
                            cap = fig_ref.get("legenda_traduzida") or fig_asset.get("legenda") or ""
                            como_ler = fig_ref.get("como_ler") or ""
                            st.markdown(
                                f'<div class="figure-caption"><strong>{fid} (p.{fig_asset["pagina"]}).</strong> {cap}'
                                + (f"<br><em>Como interpretar:</em> {como_ler}" if como_ler else "")
                                + "</div><br>",
                                unsafe_allow_html=True,
                            )

        leftover_figs = [f for fid, f in figures_map.items() if fid not in displayed_figures]
        if leftover_figs:
            st.markdown('<hr class="divider-editorial">', unsafe_allow_html=True)
            st.markdown('<div class="subsection-heading">Figuras adicionais do artigo</div>', unsafe_allow_html=True)
            for fig_asset in leftover_figs:
                st.image(fig_asset["png_bytes"], use_container_width=True)
                st.markdown(
                    f'<div class="figure-caption"><strong>{fig_asset["id"]} (p.{fig_asset["pagina"]}).</strong> '
                    f'{fig_asset.get("legenda_original", "")}</div><br>',
                    unsafe_allow_html=True,
                )

        if note.get("limites_e_escopo"):
            st.markdown('<hr class="divider-editorial">', unsafe_allow_html=True)
            st.markdown(
                f"""
                <div class="callout-box">
                    <div class="callout-title">Escopo experimental e limitações</div>
                    <div>{note["limites_e_escopo"]}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # -------------------------------------------------------------------------
    # ABA 2: ARTIGO ORIGINAL (VISUALIZAÇÃO DA PÁGINA + TEXTO + TABELA FACTUAL)
    # -------------------------------------------------------------------------
    with tab_original:
        total_p = max(1, len(pages_text))
        col_nav, col_info = st.columns([2, 5])
        with col_nav:
            chosen_page = st.number_input(
                "Ir para a página do PDF",
                min_value=1,
                max_value=total_p,
                value=st.session_state["selected_pdf_page"],
                step=1,
            )
            st.session_state["selected_pdf_page"] = int(chosen_page)
        with col_info:
            st.caption("Use os selos `p.X` da nota para conferir diretamente a página original do artigo aqui.")

        c_img, c_txt = st.columns([1.3, 1])
        with c_img:
            if pdf_bytes:
                page_img = render_pdf_page_image(pdf_bytes, int(chosen_page), dpi=175)
                st.image(page_img, caption=f"Página {chosen_page} de {total_p}", use_container_width=True)
        with c_txt:
            st.markdown(f"#### Texto extraído — Página {chosen_page}")
            page_str = pages_text[int(chosen_page) - 1]["text"] if pages_text else ""
            st.text_area("Texto da página", value=page_str, height=580, label_visibility="collapsed")

        with st.expander("Tabela de métricas e valores verificados (base interna)"):
            metrics = raw_facts.get("metricas_brutas") or []
            if metrics:
                st.dataframe(metrics, use_container_width=True)
            else:
                st.write("Nenhuma métrica tabular registrada.")

    # -------------------------------------------------------------------------
    # ABA 3: PERGUNTAR AO ARTIGO (CHAT COM RIGOR CIENTÍFICO)
    # -------------------------------------------------------------------------
    with tab_chat:
        st.caption("As respostas consultam diretamente o PDF original e preservam rigorosamente unidades e páginas.")
        suggestions = note.get("perguntas_sugeridas") or []
        if suggestions and not st.session_state["chat_history"]:
            st.markdown("**Sugestões rápidas:**")
            cols_s = st.columns(len(suggestions))
            for idx_s, sug in enumerate(suggestions):
                if cols_s[idx_s].button(sug, key=f"sug_{idx_s}", use_container_width=True):
                    st.session_state["pending_question"] = sug

        for msg in st.session_state["chat_history"]:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

        user_q = st.chat_input("Faça uma pergunta específica sobre método, mecanismo, figura ou resultado...")
        if st.session_state.get("pending_question"):
            user_q = st.session_state.pop("pending_question")

        if user_q:
            st.session_state["chat_history"].append({"role": "user", "content": user_q})
            with st.chat_message("user"):
                st.markdown(user_q)

            with st.chat_message("assistant"):
                if not api_key:
                    st.error("Configure sua chave da API do Gemini na barra lateral.")
                else:
                    with st.spinner("Consultando o artigo original..."):
                        try:
                            client = genai.Client(api_key=api_key)
                            pdf_part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
                            chat_sys = (
                                f"Você é um assistente científico respondendo em {selected_language} "
                                "exclusivamente com base no PDF anexado. "
                                "Cite sempre a página exata entre parênteses, ex.: (p. 3). "
                                "Mantenha rigor absoluto com números e unidades (especialmente μM vs mM). "
                                "Distinga o que foi demonstrado experimentalmente do que é hipótese dos autores. "
                                "Use Unicode limpo para fórmulas e unidades, sem código LaTeX bruto."
                            )
                            chat_chain = build_model_fallback_chain(
                                primary_model=st.session_state.get("last_used_model") or selected_model,
                                discovered_models=st.session_state["discovered_models"],
                                enable_fallback=auto_fallback_opt,
                            )
                            answer, chat_model = call_gemini_resilient(
                                client=client,
                                model_chain=chat_chain,
                                contents=[pdf_part, f"Pergunta do leitor: {user_q}"],
                                system_instruction=chat_sys,
                                temperature=0.15,
                                expect_json=False,
                                max_retries_per_model=3,
                            )
                            answer = str(answer or "Não foi possível gerar resposta.")
                            st.markdown(answer)
                            st.session_state["chat_history"].append({"role": "assistant", "content": answer})
                        except Exception as exc:
                            st.error(f"Erro ao consultar a IA: {exc}")
