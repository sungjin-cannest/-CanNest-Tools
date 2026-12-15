from concurrent.futures import ThreadPoolExecutor
import datetime
import hashlib
import io
import inspect as _inspect
import json
import os
import re
import time
import uuid
import zipfile
from zoneinfo import ZoneInfo

try:
    import pymupdf as fitz  # PyMuPDF 최신 버전
except ImportError:
    import fitz  # 구버전 호환
# [수정] 새 Gemini 라이브러리(google-genai) 우선 사용 — 구버전(google-generativeai)은 지원 종료되었고
# '생각 단계(thinking)' 길이를 조절할 수 없어 Gemini 3.x에서 느림
try:
    from google import genai as gg
    from google.genai import types as gtypes
    NEW_SDK = True
except ImportError:
    import google.generativeai as genai
    NEW_SDK = False

from PIL import Image, ImageDraw, ImageFont, ImageOps
import pillow_heif  # HEIC 지원 라이브러리
import streamlit as st

# 📌 가장 먼저 실행되어야 하는 Streamlit 페이지 설정
# 앱 이름 (브라우저 탭·로그인 화면)
APP_NAME = "CanNest 통합 업무 시스템"
st.set_page_config(page_title=APP_NAME, layout="wide")

# DOCX 파싱 지원
try:
    import docx
    from docx.shared import RGBColor
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# HEIC 이미지 지원 등록 및 고해상도 제한 해제
pillow_heif.register_heif_opener()
Image.MAX_IMAGE_PIXELS = None

# [수정] 메모리 절약 — PDF 페이지를 그릴 때마다 PyMuPDF가 풀어놓은 사진을 메모리에 계속 쌓아두어
# 스캔본 100페이지 이상이면 1GB 가까이 올라가 앱이 튕겼음 → 페이지를 그린 직후 그 캐시를 비움
# (스캔본 120페이지 기준: 474MB → 218MB)
import gc
_orig_get_pixmap = fitz.Page.get_pixmap

def _get_pixmap_low_memory(self, *args, **kwargs):
    pix = _orig_get_pixmap(self, *args, **kwargs)
    try:
        fitz.TOOLS.store_shrink(100)
    except Exception:
        pass
    return pix

fitz.Page.get_pixmap = _get_pixmap_low_memory

# [수정] 메모리 한도 초과(앱 멈춤) 방지 — 파이썬이 다 쓴 메모리를 서버에 돌려주지 않고 계속 쥐고 있어서
# 작업을 할수록 사용량이 쌓이다가 한도를 넘었음.
#  - 큰 덩어리(1MB 이상: 사진·PDF 페이지)는 다 쓰면 바로 서버에 반납되도록 설정
#  - 동시 작업용 메모리 구역 수를 2개로 제한 (구역마다 메모리가 따로 쌓이는 문제)
#  - 큰 작업이 끝날 때마다 남은 빈 메모리를 서버에 반납 (malloc_trim)
import ctypes

@st.cache_resource(show_spinner=False)
def _get_libc():
    try:
        libc = ctypes.CDLL("libc.so.6")
        libc.mallopt(-8, 2)            # M_ARENA_MAX = 2
        libc.mallopt(-3, 1024 * 1024)  # M_MMAP_THRESHOLD = 1MB (고정)
        return libc
    except Exception:
        return None

_LIBC = _get_libc()

def free_memory():
    """큰 작업이 끝난 뒤 PDF 캐시와 파이썬 메모리 정리 + 빈 메모리를 서버에 반납"""
    try:
        fitz.TOOLS.store_shrink(100)
    except Exception:
        pass
    gc.collect()
    if _LIBC is not None:
        try:
            _LIBC.malloc_trim(0)
        except Exception:
            pass

def open_image_small(file_bytes, max_dim):
    """
    [수정] 사진을 처음부터 작게 읽기 — 휴대폰 사진(HEIC 4800만 화소 등)을 원본 크기로 펼친 뒤
    회전·변환할 때마다 복사본이 생겨 사진 1장에 수백 MB를 썼음.
    먼저 줄이고(JPEG는 작은 크기로 바로 읽음) 그다음 회전·색 변환.
    """
    img = Image.open(io.BytesIO(file_bytes))
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")
    return img

LOCAL_TZ = ZoneInfo("America/Vancouver")

# Streamlit 버전에 따라 '가로 꽉 채우기' 옵션 이름이 다름 (신버전: width="stretch")
try:
    _WIDE = {"width": "stretch"} if "width" in _inspect.signature(st.download_button).parameters else {"use_container_width": True}
except Exception:
    _WIDE = {"use_container_width": True}

HANGUL_RE = re.compile(r"[\u3131-\u318E\uAC00-\uD7A3]")

def safe_download_button(label, data=None, file_name=None, mime=None, **kwargs):
    """다운로드 버튼 (예비 링크는 큰 파일에서 글자가 그대로 보이는 문제가 있어 제거)"""
    return st.download_button(label, data=data, file_name=file_name, mime=mime, **kwargs)

IMAGE_EXTS = ('.jpg', '.jpeg', '.png', '.heic', '.heif', '.webp')

# ==========================================
# 0. Secrets 안전 검사 및 보안 비밀번호 설정
# ==========================================
if "APP_PASSWORD" not in st.secrets or "GEMINI_API_KEY" not in st.secrets:
  st.error("⚠️ Streamlit Cloud의 Secrets 설정이 필요합니다.")
  st.info(
      "우측 하단 [Manage app] -> [Settings] -> [Secrets]에 GEMINI_API_KEY와"
      " APP_PASSWORD를 입력해 주세요."
  )
  st.stop()


def check_password():
  def password_entered():
    if st.session_state["password"] == st.secrets["APP_PASSWORD"]:
      st.session_state["password_correct"] = True
      del st.session_state["password"]
    else:
      st.session_state["password_correct"] = False

  if "password_correct" not in st.session_state:
    st.title(f"🔒 {APP_NAME}")
    st.text_input(
        "접속 비밀번호를 입력하세요",
        type="password",
        on_change=password_entered,
        key="password",
    )
    return False
  elif not st.session_state["password_correct"]:
    st.title(f"🔒 {APP_NAME}")
    st.text_input(
        "접속 비밀번호를 입력하세요",
        type="password",
        on_change=password_entered,
        key="password",
    )
    st.error("비밀번호가 틀렸습니다.")
    return False
  return True


if not check_password():
  st.stop()

# ==========================================
# 1. API 키 및 모델 설정 (공통 - 모든 메뉴)
# ==========================================
GEMINI_API_KEY = st.secrets["GEMINI_API_KEY"]

@st.cache_resource(show_spinner=False)
def get_gemini_client(api_key):
    return gg.Client(api_key=api_key)

if NEW_SDK:
    gclient = get_gemini_client(GEMINI_API_KEY)
else:
    genai.configure(api_key=GEMINI_API_KEY)

# 생각 단계 길이: low = 빠름 (질문지 칸 채우기는 깊은 추론보다 정확한 옮겨 적기가 중요)
THINKING_LEVEL = "low"

# [수정] Google이 구모델을 계속 종료하므로(2.5/3.5/3.6 → 신규 사용자 차단),
# 최신 모델 우선 + 모두 막히면 이 API 키로 쓸 수 있는 최신 Flash 모델을 자동으로 찾아 사용
CANDIDATE_MODELS = ['gemini-3.8-flash', 'gemini-flash-latest', 'gemini-3.7-flash']

def _is_model_gone(msg):
    m = msg.lower()
    return ("404" in m or "not found" in m or "no longer available" in m
            or "not supported" in m or "deprecated" in m)

@st.cache_data(ttl=6 * 3600, show_spinner=False)
def discover_flash_models():
    """API 키로 사용 가능한 모델 목록에서 텍스트 생성용 Flash 모델을 최신 버전 순으로 반환."""
    found = []
    try:
        models = gclient.models.list() if NEW_SDK else genai.list_models()
        for m in models:
            name = m.name.split("/")[-1]
            methods = (getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None) or [])
            if "generateContent" not in methods or "flash" not in name:
                continue
            if any(x in name for x in ("lite", "image", "tts", "live", "audio", "embedding", "exp", "preview")):
                continue
            ver = re.findall(r"gemini-(\d+(?:\.\d+)?)", name)
            found.append((float(ver[0]) if ver else 0.0, name))
    except Exception:
        return []
    found.sort(reverse=True)
    return [n for _, n in found]

def clean_text(s):
    """
    [수정] PDF/Word에서 읽은 글자 중 깨진 특수문자(쪼개진 이모지 등 'surrogate')를 정리.
    이게 남아 있으면 Gemini 전송 시 "'utf-8' codec can't encode ... surrogates not allowed" 오류가 납니다.
    - 짝이 맞는 조각은 원래 글자로 복원, 짝 없는 조각은 제거
    """
    if not isinstance(s, str):
        return s
    try:
        s.encode("utf-8")
        return s  # 문제 없으면 그대로
    except UnicodeEncodeError:
        pass
    fixed = s.encode("utf-16", "surrogatepass").decode("utf-16", "replace")
    return fixed.replace("\ufffd", "")

def _clean_contents(contents):
    out = []
    for c in contents:
        if isinstance(c, str):
            out.append(clean_text(c))
        elif isinstance(c, dict) and isinstance(c.get("data"), str):
            out.append({**c, "data": clean_text(c["data"])})
        else:
            out.append(c)
    return out

def _to_new_sdk_parts(contents):
    parts = []
    for c in contents:
        if isinstance(c, dict) and "data" in c:
            data = c["data"] if isinstance(c["data"], bytes) else str(c["data"]).encode("utf-8")
            parts.append(gtypes.Part.from_bytes(data=data, mime_type=c.get("mime_type", "application/octet-stream")))
        else:
            parts.append(c)
    return parts

def _call_model(model_name, contents, json_mode, thinking_level):
    if NEW_SDK:
        cfg = {}
        if json_mode:
            cfg["response_mime_type"] = "application/json"
        if thinking_level:
            cfg["thinking_config"] = gtypes.ThinkingConfig(thinking_level=thinking_level)
        if json_mode and not model_name.startswith("gemini-3") and "latest" not in model_name:
            cfg["temperature"] = 0  # 메뉴 5 + 구모델에만 (Gemini 3는 temperature 무시)
        return gclient.models.generate_content(
            model=model_name, contents=_to_new_sdk_parts(contents),
            config=gtypes.GenerateContentConfig(**cfg))
    gen_config = {}
    if json_mode:
        gen_config = {"temperature": 0, "response_mime_type": "application/json"}
    return genai.GenerativeModel(model_name, generation_config=gen_config).generate_content(contents)

def safe_generate_content(contents, json_mode=False, thinking=None):
    """
    모든 메뉴 공통 AI 호출. 모델 폴백 + 일시적 오류(429/500/503) 재시도. 걸린 시간과 모델을 session_state에 기록.
    - thinking: None이면 모델 기본값, "low"면 빠르게
    """
    contents = _clean_contents(contents)
    last_error = None
    # 지난번에 성공한 모델을 먼저 시도 → 매번 종료된 모델부터 두드리지 않음
    working = st.session_state.get("gemini_working_model")
    order = ([working] if working else []) + CANDIDATE_MODELS
    tried = set()

    def model_iter():
        for n in order:
            yield n
        for n in discover_flash_models():  # 위 후보가 모두 막혔을 때만 목록 조회
            yield n

    for model_name in model_iter():
        if model_name in tried:
            continue
        tried.add(model_name)
        use_thinking = thinking if NEW_SDK else None
        attempt = 0
        while attempt < 3:
            t0 = time.time()
            try:
                resp = _call_model(model_name, contents, json_mode, use_thinking)
                st.session_state["gemini_working_model"] = model_name
                st.session_state["gemini_last_run"] = {"model": model_name, "seconds": round(time.time() - t0, 1)}
                return resp
            except Exception as e:
                last_error = e
                msg = str(e).lower()
                if any(k in msg for k in ("credits are depleted", "prepayment", "billing", "api key not valid",
                                          "api_key_invalid", "permission denied", "quota exceeded for quota metric")):
                    # 결제/키 문제는 재시도해도 소용없음 → 바로 안내
                    raise RuntimeError(
                        "Gemini API 결제 또는 API 키 문제로 분석할 수 없습니다. "
                        "AI Studio(https://ai.studio/projects)에서 크레딧 잔액·결제 설정·API 키를 확인해 주세요. "
                        f"(원본 오류: {e})") from e
                if use_thinking and "thinking" in msg:
                    use_thinking = None  # 생각 단계 설정을 지원하지 않는 모델 → 설정 없이 다시
                    continue
                if _is_model_gone(msg):
                    break  # 다음 모델로
                if any(k in msg for k in ["429", "500", "503", "unavailable", "overloaded", "deadline", "resource exhausted"]):
                    attempt += 1
                    try:  # 왜 오래 걸리는지 화면에 알려줌
                        st.toast(f"AI 서버가 바빠서 다시 시도 중입니다… ({attempt}/3, {model_name})")
                    except Exception:
                        pass
                    time.sleep(2 * attempt)
                    continue  # 같은 모델 재시도
                raise
        # 재시도 소진 또는 404 → 다음 모델
    if last_error is not None and _is_model_gone(str(last_error)):
        raise RuntimeError(
            f"사용 가능한 Gemini 모델을 찾지 못했습니다 (시도: {', '.join(tried)}). "
            f"코드의 CANDIDATE_MODELS에 Google이 안내하는 최신 모델명을 추가해 주세요. 원본 오류: {last_error}")
    raise last_error

def parse_json_response(text):
    """```json 펜스, 앞뒤 설명문이 붙어도 JSON만 추출."""
    t = (text or "").strip()
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", t, flags=re.IGNORECASE)
    try:
        return json.loads(t)
    except json.JSONDecodeError:
        start, end = t.find("{"), t.rfind("}")
        if start != -1 and end > start:
            return json.loads(t[start:end + 1])
        raise

# ==========================================
# 2. MS Word (.doc / .docx) 텍스트 추출 엔진
# ==========================================
def read_word_document_text(file_bytes, file_name=""):
  try:
    doc_obj = docx.Document(io.BytesIO(file_bytes))
    text_list = [p.text for p in doc_obj.paragraphs if p.text.strip()]
    for table in doc_obj.tables:
      for row in table.rows:
        row_txt = " | ".join(
            [cell.text.strip() for cell in row.cells if cell.text.strip()]
        )
        if row_txt:
          text_list.append(row_txt)
    full_text = "\n".join(text_list)
    if len(full_text.strip()) > 10:
      return full_text
  except Exception:
    pass

  try:
    raw_bytes = file_bytes
    text_utf16 = raw_bytes.decode("utf-16le", errors="ignore")
    cleaned = re.sub(r"[^\w\s\.,\-\:\/@\(\)\?\!\'\"]+", " ", text_utf16)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if len(cleaned) > 30:
      return cleaned
  except Exception:
    pass

  try:
    text_ascii = file_bytes.decode("latin1", errors="ignore")
    cleaned = re.sub(r"[^\w\s\.,\-\:\/@\(\)\?\!\'\"]+", " ", text_ascii)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned
  except Exception:
    return ""


# ==========================================
# 3. 공통 캐싱 및 스마트 글자 크기 조절 함수
# ==========================================
@st.cache_data(ttl=3600, show_spinner=False)
def load_pdf_bytes_cached(file_path):
  if os.path.exists(file_path):
    with open(file_path, "rb") as f:
      return f.read()
  return None


def get_preloaded_file_bytes(file_names):
  for fn in file_names:
    data = load_pdf_bytes_cached(fn)
    if data:
      return data
  return None


def process_uploaded_file_to_image(file_obj):
  file_bytes = file_obj.getvalue()
  fname = file_obj.name.lower()

  if fname.endswith((".doc", ".docx")):
    text = read_word_document_text(file_bytes, file_obj.name)
    img = Image.new("RGB", (800, 1000), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    display_str = (
        f"[Word Document: {file_obj.name}]\n\n"
        + (text[:800] if text else "Word Document Content")
    )
    draw.text((40, 40), display_str, fill=(0, 0, 0))
    return img
  elif file_obj.type == "application/pdf" or fname.endswith(".pdf"):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    page = doc.load_page(0)
    pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    doc.close()
  else:
    img = open_image_small(file_bytes, 1800)

  max_dim = max(img.width, img.height)
  if max_dim > 1800:
    ratio = 1800.0 / float(max_dim)
    new_size = (int(img.width * ratio), int(img.height * ratio))
    img = img.resize(new_size, Image.Resampling.LANCZOS)

  buf = io.BytesIO()
  img.save(buf, format="JPEG", quality=75)
  buf.seek(0)
  return Image.open(buf)


def format_full_name(surname, given_name):
  s = surname.strip()
  g = given_name.strip()
  if not s and not g:
    return ""
  if not s:
    return g
  if not g:
    return s
  return f"{g} {s}"


def set_smart_widget_value(
    widget, value, default_fontsize=11, min_fontsize=5.5
):
  val_str = str(value) if value is not None else ""
  widget.field_value = val_str

  if hasattr(widget, "field_flags") and widget.field_flags:
    widget.field_flags &= ~1

  try:
    widget.text_font = "Cour"
  except Exception:
    try:
      widget.text_font = "Courier"
    except Exception:
      pass

  if val_str and hasattr(widget, "rect"):
    box_width = widget.rect.width - 4
    if box_width > 0:
      try:
        if os.path.exists("cour.ttf"):
          font = fitz.Font(fontfile="cour.ttf")
        else:
          font = fitz.Font("courier")

        len_at_default = font.text_length(val_str, fontsize=default_fontsize)
        if len_at_default > box_width:
          len_at_1 = font.text_length(val_str, fontsize=1)
          if len_at_1 > 0:
            scaled_size = box_width / len_at_1
            widget.text_fontsize = max(
                min_fontsize, min(default_fontsize, scaled_size)
            )
          else:
            widget.text_fontsize = default_fontsize
        else:
          widget.text_fontsize = default_fontsize
      except Exception:
        widget.text_fontsize = default_fontsize
    else:
      widget.text_fontsize = default_fontsize
  else:
    widget.text_fontsize = default_fontsize

  widget.update()


def embed_courier_in_doc(doc):
  if not os.path.exists("cour.ttf"):
    return

  try:
    page = doc[0]
    font_xrefs = {}
    for alias in ["Cour", "Courier", "CoNi", "CourierNew", "CourierNewPSMT"]:
      try:
        xref = page.insert_font(fontfile="cour.ttf", fontname=alias)
        font_xrefs[alias] = xref
      except Exception:
        pass

    catalog_xref = doc.pdf_catalog()
    acroform_res = doc.xref_get_key(catalog_xref, "AcroForm")

    acroform_xref = None
    if acroform_res[0] == "xr":
      acroform_xref = int(acroform_res[1].split()[0])
    elif acroform_res[0] == "dict":
      acroform_xref = catalog_xref

    if acroform_xref and font_xrefs:
      font_dict_entries = " ".join(
          [f"/{alias} {xref} 0 R" for alias, xref in font_xrefs.items()]
      )
      doc.xref_set_key(acroform_xref, "DR/Font", f"<< {font_dict_entries} >>")
  except Exception:
    pass


def page_to_image_pdf_page(new_doc, src_doc, page_idx, rotation=0, dpi=200):
  page = src_doc.load_page(page_idx)
  zoom = dpi / 72.0
  pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
  img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

  if rotation % 360 != 0:
    img = img.rotate(-rotation, expand=True)

  buf = io.BytesIO()
  img.save(buf, format="JPEG", quality=92, optimize=True)
  buf.seek(0)

  page_w = img.width * 72.0 / dpi
  page_h = img.height * 72.0 / dpi
  pdf_page = new_doc.new_page(width=page_w, height=page_h)
  pdf_page.insert_image(pdf_page.rect, stream=buf.getvalue())


def _unlock_field_without_redraw(doc, xref):
  """칸 자신과 상위 칸의 ReadOnly(잠금) 표시만 지움 — 값·체크 상태·모양은 그대로"""
  seen = set()
  while xref and xref not in seen:
    seen.add(xref)
    try:
      ff = doc.xref_get_key(xref, "Ff")
      if ff[0] == "int" and int(ff[1]) & 1:
        doc.xref_set_key(xref, "Ff", str(int(ff[1]) & ~1))
      par = doc.xref_get_key(xref, "Parent")
      xref = int(par[1].split()[0]) if par[0] == "xref" else None
    except Exception:
      break


def sanitize_and_unlock_pdf(pdf_bytes):
  try:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    for page in doc:
      for widget in list(page.widgets()):
        field_type_str = getattr(widget, "field_type_string", "").lower()
        if (
            "sig" in field_type_str
            or widget.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE
        ):
          page.delete_widget(widget)
        else:
          # [수정] 칸을 '다시 그리기(update)' 하지 않고 잠금(ReadOnly) 표시만 지움.
          # 다시 그리면 일부 질문지(iLovePDF 등으로 저장된 파일)에서 선택값이 각 질문의
          # 마지막 선택지(이혼, NO 등)로 바뀌고, 글자 칸은 글꼴이 바뀌어 한글이 깨질 수 있었음.
          _unlock_field_without_redraw(doc, widget.xref)

    doc.set_metadata({})

    out_buf = io.BytesIO()
    doc.save(out_buf, deflate=True)
    doc.close()
    return out_buf.getvalue()
  except Exception:
    return pdf_bytes


def prepare_document_for_gemini(file_bytes, mime_type, file_name=""):
  ext = os.path.splitext(file_name)[1].lower() if file_name else ""
  if (
      "word" in mime_type.lower()
      or "doc" in mime_type.lower()
      or ext in [".doc", ".docx"]
  ):
    word_text = read_word_document_text(file_bytes, file_name)
    if word_text:
      return [
          f"\n--- [Word Document: {file_name}] ---\n{word_text[:20000]}\n"
      ]

  if "pdf" in mime_type.lower():
    try:
      doc = fitz.open(stream=file_bytes, filetype="pdf")
      text = ""
      for page in doc:
        text += page.get_text("text") + "\n"
        for widget in page.widgets():
            if widget.field_value:
                text += f"{widget.field_name}: {widget.field_value}\n"

      if len(text.strip()) > 100:
        return [f"\n--- [Document: {file_name}] ---\n{text[:20000]}\n"]
      else:
        images = []
        for page_num in range(min(len(doc), 10)):
          page = doc.load_page(page_num)
          pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5))
          img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
          buf = io.BytesIO()
          img.save(buf, format="JPEG", quality=70)
          buf.seek(0)
          images.append({"mime_type": "image/jpeg", "data": buf.getvalue()})
        return images
    except Exception:
      pass
  return [{"mime_type": mime_type, "data": file_bytes}]


def batch_process_client_files(client_files):
  def worker(f):
    mime = f.type if f.type else "application/pdf"
    return prepare_document_for_gemini(f.getvalue(), mime, f.name)

  with ThreadPoolExecutor(max_workers=2) as executor:  # [수정] 4→2: 동시에 펼치는 PDF 수를 줄여 순간 메모리 절반
    results = list(executor.map(worker, client_files))

  flat_contents = []
  for res in results:
    flat_contents.extend(res)
  return flat_contents


def is_minor(dob_str):
  try:
    birth_date = datetime.datetime.strptime(dob_str, "%Y-%m-%d").date()
    today = datetime.date.today()
    age = (
        today.year
        - birth_date.year
        - ((today.month, today.day) < (birth_date.month, birth_date.day))
    )
    return age < 19
  except Exception:
    return True


# ==========================================
# 4. PDF 서식 채우기 로직
# ==========================================
def extract_imm5476_info(image):
  # 💡 AI 프롬프트 업데이트: 이메일과 주소/전화번호 추출 지시 추가
  prompt = """
    Analyze this document (which may be an identity document or an existing application form like IMM 5476) carefully.
    Extract the following details into exact JSON structure:
    - surname: Family name converted to Title Case (First letter capitalized, e.g., 'KIM' -> 'Kim')
    - given_name: Given names converted to Title Case (e.g., 'EUN SUN' -> 'Eun Sun')
    - dob: Date of birth in YYYY-MM-DD format (if available, else "")
    - uci: UCI numbers only if present (10 digits or 8 digits), else empty string
    - email: Email address if present, else empty string
    - address_phone: Residential/Mailing address or telephone number if present, else empty string
    Return ONLY raw valid JSON object without markdown or code formatting.
    """
  try:
    response = safe_generate_content([prompt, image])
    clean_text = (
        response.text.strip().replace("```json", "").replace("```", "")
    )
    return json.loads(clean_text)
  except Exception as e:
    st.error(f"정보 추출 오류: {e}")
    return None


def extract_all_passports_batch(has_non_acc, images):
  prompt = f"""
    You are an expert OCR system specialized in international passports.
    I am providing {len(images)} passport image(s) in exact order.
    Order structure:
    - {'Image 1 is the non-accompanying parent passport.' if has_non_acc else 'There is no non-accompanying parent passport provided.'}
    - {'Remaining images are accompanying family members.' if (len(images) > (1 if has_non_acc else 0)) else 'No family passports provided.'}

    For EACH passport image, extract:
    - surname: Surname / Family name converted to Title Case
    - given_name: Given name(s) converted to Title Case
    - dob: Date of birth in YYYY-MM-DD format
    - passport_number: Passport number in uppercase alphanumeric
    - gender: Sex of the person, strictly "F" or "M"

    Return ONLY a raw valid JSON object:
    {{
      "non_accompanying_parent": {{
        "surname": "...", "given_name": "...", "dob": "YYYY-MM-DD", "passport_number": "...", "gender": "M"
      }} or null,
      "family_members": [
        {{ "surname": "...", "given_name": "...", "dob": "YYYY-MM-DD", "passport_number": "...", "gender": "F" }}
      ]
    }}
    """
  contents = [prompt] + images
  try:
    response = safe_generate_content(contents)
    clean_text = (
        response.text.strip().replace("```json", "").replace("```", "")
    )
    return json.loads(clean_text)
  except Exception as e:
    st.error(f"여권 일괄 추출 오류: {e}")
    return None


def extract_case_prep_info(tmpl_bytes, client_files):
  prompt = """
    You are an expert Canadian immigration case prep assistant.
    The FIRST document is a BLANK reference IRCC IMM form template.
    The REMAINING attached documents are client materials.

    Carefully scan ALL attached client documents to extract all required information matching the IMM form fields.

    [CRITICAL DETAILED EXTRACTION RULES]

    1. NAMES & GENERAL:
       - Convert ALL CAPS names to Title Case (e.g., 'Eun Sun Kim', 'Alexis Antonio').

    2. CONTACT INFORMATION:
       - Extract Telephone Number thoroughly: Type (Cell/Home/Business), Country Code, Area Code & Number, Extension.
       - Extract Mailing Address & Residential Address completely.

    3. MARITAL STATUS (Current & Previous):
       - Current Marital Status: Status, Date of Marriage/Common-Law (YYYY-MM-DD), Current Spouse Full Name, Is Spouse Canadian Citizen/PR?
       - Previous Marital Status: Has client been previously married/common-law? (Yes/No). If Yes, extract Previous Spouse Full Name, Relationship Type, From Date (YYYY-MM-DD), To Date (YYYY-MM-DD), Previous Spouse Date of Birth (YYYY-MM-DD).

    4. EDUCATION (ALL Post-Secondary Entries):
       - DO NOT extract only the highest level. Extract ALL post-secondary education history found in questionnaires, WES, transcripts, or resumes.
       - For EACH education entry, format fields with entry labels like 'Education Entry 1 - Dates', 'Education Entry 1 - Field & Level of Study', 'Education Entry 1 - School Name', 'Education Entry 1 - Location'.
       - For EACH entry, extract:
         * From Date (YYYY-MM) & To Date (YYYY-MM)
         * Field and Level of Study
         * School / Facility Name
         * City/Town, Country or Territory, Province/State (if applicable)

    5. EMPLOYMENT (10-Year History with Full Location):
       - Extract ALL employment/activity entries for the past 10 years.
       - For EACH entry, format fields with entry labels like 'Employment Entry 1 - Dates', 'Employment Entry 1 - Job Title', 'Employment Entry 1 - Company Name', 'Employment Entry 1 - Location'.
       - For EACH entry, extract:
         * From Date (YYYY-MM) & To Date (YYYY-MM)
         * Activity / Occupation / Job Title
         * Company / Employer Name
         * City/Town, Country or Territory, Province/State

    6. BACKGROUND INFORMATION (Refusals, Criminality, Military, Medical):
       - Refusal / Visa History (Q2): Has client ever overstayed status, been refused a visa/permit, or been denied entry/ordered to leave Canada or any other country? (Yes/No). Provide full details/explanation if Yes.
       - Criminal History (Q3): Has client ever committed, been arrested for, charged with, or convicted of any criminal offense? (Yes/No). Provide full details if Yes.
       - Military / Police / Defense Service (Q4): Did client serve in military, militia, police, or civil defense unit? (Yes/No). If Yes, provide exact dates of service and countries served.
       - Medical History (Q1): Any TB history or physical/mental disorder requiring social/health services? (Yes/No) + details.

    7. CURRENT RESIDENCE PERMIT DATES:
       - Status, From date (YYYY-MM-DD), and To date (YYYY-MM-DD) MUST be extracted directly from current permit/visa documents.

    8. MISMATCH DETECTION:
       - If there is a mismatch across documents for any field, set value strictly as:
         "⚠️ 정보 불일치 (재확인 필요): [Doc A] ValueA vs [Doc B] ValueB"

    Return ONLY a raw valid JSON object in this exact shape:
    {
      "sections": [
        {
          "section": "Section Name (e.g. Personal Details, Contact Information, Education, Employment, Background Information)",
          "fields": [
            { "field": "Field Label", "value": "Extracted Value or Mismatch Warning", "source": "Source Doc Name(s)" }
          ]
        }
      ]
    }
    """

  contents = [prompt]
  contents.extend(
      prepare_document_for_gemini(
          tmpl_bytes, "application/pdf", "Blank_IMM_Form.pdf"
      )
  )
  contents.extend(batch_process_client_files(client_files))

  try:
    response = safe_generate_content(contents)
    clean_text = (
        response.text.strip().replace("```json", "").replace("```", "")
    )
    return json.loads(clean_text)
  except Exception as e:
    st.error(f"서류 정리 오류: {e}")
    return None


def fill_imm5476(template_bytes, data):
  doc = fitz.open(stream=template_bytes, filetype="pdf")
  target_data = {
      "surname": data.get("surname", ""),
      "given": data.get("given_name", ""),
      "dob": data.get("dob", ""),
      "email": data.get("email", ""),
      "address_phone": data.get("address_phone", ""),
      "uci": data.get("uci", "").replace("-", ""),
      "signDate": data.get("signDate", ""),
  }
  flags = {
      "surname": False,
      "given": False,
      "dob": False,
      "email": False,
      "address_phone": False,
      "uci": False,
  }

  page_date_counters = {}

  for page_idx, page in enumerate(doc):
    page_date_counters[page_idx] = 0
    for widget in page.widgets():
      field_name = widget.field_name
      if not field_name:
        continue
      fname_lower = field_name.lower()

      val_to_set = None
      if "family name" in fname_lower and not flags["surname"]:
        val_to_set = target_data["surname"]
        flags["surname"] = True
      elif "given name" in fname_lower and not flags["given"]:
        val_to_set = target_data["given"]
        flags["given"] = True
      elif "date of birth" in fname_lower and not flags["dob"]:
        val_to_set = target_data["dob"]
        flags["dob"] = True
      elif "email" in fname_lower and not flags["email"]:
        val_to_set = target_data["email"]
        flags["email"] = True
      elif (
          ("telephone" in fname_lower or "address" in fname_lower)
          and page_idx == 0
          and not flags["address_phone"]
      ):
        val_to_set = target_data["address_phone"]
        flags["address_phone"] = True
      elif (
          "uci" in fname_lower or "unique client identifier" in fname_lower
      ) and not flags["uci"]:
        val_to_set = target_data["uci"]
        flags["uci"] = True
      elif "date" in fname_lower and "birth" not in fname_lower:
        page_date_counters[page_idx] += 1
        if page_idx == 2 and page_date_counters[page_idx] == 1:
          val_to_set = target_data["signDate"]
        elif page_idx == 3 and page_date_counters[page_idx] == 1:
          val_to_set = target_data["signDate"]

      if val_to_set is not None:
        set_smart_widget_value(widget, val_to_set, default_fontsize=9)

  embed_courier_in_doc(doc)
  doc.need_appearances(True)

  output_pdf = io.BytesIO()
  doc.save(output_pdf, deflate=True)
  doc.close()
  output_pdf.seek(0)
  return output_pdf


def fill_consent_letter(template_bytes, data):
  doc = fitz.open(stream=template_bytes, filetype="pdf")
  children = data.get("children", [])
  num_pages_needed = max(1, (len(children) + 2) // 3)
  for _ in range(num_pages_needed - 1):
    doc.insert_pdf(doc, from_page=0, to_page=0)

  for page_num in range(num_pages_needed):
    page = doc[page_num]
    page_children = children[page_num * 3 : (page_num + 1) * 3]
    child_widgets = [
        ("Information about travelling children", "yyyymmdd"),
        ("1_2", "2_2"),
        ("1_3", "2_3"),
    ]

    for widget in page.widgets():
      fname = widget.field_name.strip() if widget.field_name else ""
      if not fname:
        continue
      fname_lower = fname.lower()

      field_type_str = getattr(widget, "field_type_string", "").lower()
      if (
          "check" in field_type_str
          or "radio" in field_type_str
          or "check box" in fname_lower
          or "checkbox" in fname_lower
          or "alone" in fname_lower
      ):
        try:
          widget.field_value = "Off"
          widget.update()
        except Exception:
          pass
        continue

      val_to_set = None
      if fname == "1":
        val_to_set = data.get("non_acc_name", "")
      elif fname == "2":
        val_to_set = data.get("non_acc_address", "")
      elif fname == "3":
        val_to_set = data.get("non_acc_phone", "")
      elif fname == "email":
        val_to_set = data.get("non_acc_email", "")
      elif (
          fname
          == "This child or these children hashave my or our consent to"
          " travel with"
      ):
        val_to_set = data.get("acc_name", "")
      elif fname == "Relationship with Children 1":
        val_to_set = data.get("acc_relationship", "")
      elif fname == "Relationship with Children 2":
        val_to_set = data.get("acc_passport", "")
      elif fname == "I give my consent for this child to travel to":
        val_to_set = "Canada"
      elif fname == "2_4" or fname_lower == "to stay with":
        val_to_set = data.get("acc_name", "")
      elif fname == "At the following addresses 1":
        val_to_set = data.get("trip_address", "")
      elif fname == "At the following addresses 2":
        val_to_set = data.get("trip_phone", "")
      elif fname == "email_2":
        val_to_set = data.get("trip_email", "")
      elif fname == "yyyymmdd_2":
        val_to_set = data.get("sign_date", "")
      elif (
          fname == "1_4"
          or "travel date" in fname_lower
          or fname_lower == "date"
          or "from" in fname_lower
          or "departure" in fname_lower
          or "start date" in fname_lower
      ):
        val_to_set = data.get("trip_date", "")
      elif (
          fname_lower == "to"
          or "return" in fname_lower
          or "end date" in fname_lower
      ):
        val_to_set = ""
      else:
        for idx, (name_key, dob_key) in enumerate(child_widgets):
          if idx < len(page_children):
            if fname == name_key:
              val_to_set = page_children[idx].get("name", "")
            elif fname == dob_key:
              val_to_set = page_children[idx].get("dob", "")

      if val_to_set is not None:
        set_smart_widget_value(widget, val_to_set, default_fontsize=11)

  embed_courier_in_doc(doc)
  doc.need_appearances(True)

  output_pdf = io.BytesIO()
  doc.save(output_pdf, deflate=True)
  doc.close()
  output_pdf.seek(0)
  return output_pdf


# ==========================================
# 5. CRM 스마트 압축 및 PDF 안전 병합 엔진
# ==========================================
def process_and_compress_file(
    file_bytes, mime_type, target_filename, already_sanitized: bool = False
):
  is_jpeg = target_filename.lower().endswith((".jpg", ".jpeg"))

  if is_jpeg:
    img = open_image_small(file_bytes, 2000)

    max_dim = max(img.width, img.height)
    if max_dim > 2000:
      ratio = 2000.0 / float(max_dim)
      img = img.resize(
          (int(img.width * ratio), int(img.height * ratio)),
          Image.Resampling.LANCZOS,
      )

    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=80, optimize=True)
    buf.seek(0)
    return buf.getvalue(), "image/jpeg"

  else:
    if "pdf" in mime_type.lower():
      doc = fitz.open(stream=file_bytes, filetype="pdf")

      total_text_len = 0
      has_widgets = False

      for page_idx in range(min(len(doc), 5)):
        page = doc.load_page(page_idx)
        text = page.get_text("text").strip()
        total_text_len += len(text)
        if list(page.widgets()):
          has_widgets = True
        if total_text_len > 50:
          break

      if total_text_len > 50 or has_widgets:
        doc.close()
        if already_sanitized:
          return file_bytes, "application/pdf"
        else:
          return sanitize_and_unlock_pdf(file_bytes), "application/pdf"

      new_doc = fitz.open()
      target_dpi = 150
      quality = 65

      for page in doc:
        rot = page.rotation % 360
        if rot in (90, 270):
          eff_width = page.rect.height
          eff_height = page.rect.width
        else:
          eff_width = page.rect.width
          eff_height = page.rect.height

        zoom = target_dpi / 72.0
        if max(eff_width, eff_height) > 2000:
          zoom = 1.0

        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

        img_buf = io.BytesIO()
        img.save(img_buf, format="JPEG", quality=quality, optimize=True)
        img_buf.seek(0)

        new_page_width = pix.width / zoom
        new_page_height = pix.height / zoom
        pdf_page = new_doc.new_page(
            width=new_page_width, height=new_page_height
        )
        pdf_page.insert_image(pdf_page.rect, stream=img_buf.getvalue())

      output_pdf = io.BytesIO()
      new_doc.save(output_pdf, deflate=True, garbage=4)
      new_doc.close()
      doc.close()

      compressed_bytes = output_pdf.getvalue()
      final_bytes = (
          compressed_bytes
          if len(compressed_bytes) < len(file_bytes)
          else file_bytes
      )
      if already_sanitized:
        return final_bytes, "application/pdf"
      else:
        return sanitize_and_unlock_pdf(final_bytes), "application/pdf"

    else:
      target_dpi = 150
      quality = 70
      img = open_image_small(file_bytes, 1800)

      max_dim = max(img.width, img.height)
      if max_dim > 1800:
        ratio = 1800.0 / float(max_dim)
        img = img.resize(
            (int(img.width * ratio), int(img.height * ratio)),
            Image.Resampling.LANCZOS,
        )

      img_buf = io.BytesIO()
      img.save(img_buf, format="JPEG", quality=quality, optimize=True)
      img_buf.seek(0)

      new_doc = fitz.open()
      page_width = img.width * 72.0 / target_dpi
      page_height = img.height * 72.0 / target_dpi
      pdf_page = new_doc.new_page(width=page_width, height=page_height)

      pdf_page.insert_image(pdf_page.rect, stream=img_buf.getvalue())

      output_pdf = io.BytesIO()
      new_doc.save(output_pdf)
      new_doc.close()

      compressed_bytes = output_pdf.getvalue()
      if already_sanitized:
        return compressed_bytes, "application/pdf"
      else:
        return sanitize_and_unlock_pdf(compressed_bytes), "application/pdf"



# ==========================================
# 5-0. [메뉴 4] 질문지 파일명 코드 고정
# ==========================================
# [수정] 질문지 파일명이 'QA_Work Permit Extension'처럼 제각각 나오던 문제 →
# AI 결과를 한 번 더 검사해서 정해진 코드(WP / OWP / SP / EEBC / BCPNP)로 바꿈
# 순서 중요: 더 구체적인 것부터 (EEBC → EE, Working Holiday/OWP → WP, Visitor Record → TRV)
QA_CODE_RULES = [
    ("EEBC", r"eebc|express\s*entry\s*bc"),
    ("BCPNP", r"bc\s*-?\s*pnp|provincial\s*nominee|pnp"),
    ("EE", r"\bee\b|express\s*entry|익스프레스"),
    ("WH", r"\bwh\b|working\s*holiday|\biec\b|워킹\s*홀리데이|워홀"),
    ("OWP", r"\bowp\b|open\s*work"),
    ("VR", r"\bvr\b|visitor\s*record|visitor\s*extension|방문\s*연장|방문자\s*기록"),
    ("TRV", r"\btrv\b|temporary\s*resident\s*visa|visitor\s*visa|tourist\s*visa|방문\s*비자|관광\s*비자"),
    ("SP", r"\bsp\b|study|student|학생|학업"),
    ("WP", r"\bwp\b|work|pgwp|lmia|취업|워크"),
]

def normalize_qa_filename(filename):
    """'홍길동_QA_Work Permit Extension_2025.01.14.pdf' → '홍길동_QA_WP_2025.01.14.pdf'"""
    if not filename or not re.search(r"_QA_", filename, re.I):
        return filename
    m = re.match(r"^(.*?)_QA_(.*)$", filename, re.I)
    if not m:
        return filename
    name, rest = m.group(1), m.group(2)
    ext = ""
    em = re.search(r"\.(pdf|jpe?g|docx?|png)$", rest, re.I)
    if em:
        ext, rest = em.group(0), rest[:em.start()]
    dm = re.search(r"\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}", rest)
    date = ""
    if dm:
        y, mo, d = re.split(r"[.\-/]", dm.group(0))
        date = f"{y}.{int(mo):02d}.{int(d):02d}"
        rest = (rest[:dm.start()] + rest[dm.end():])
    type_text = rest.replace("_", " ").strip()
    code = next((c for c, pat in QA_CODE_RULES if re.search(pat, type_text, re.I)), None)
    if code is None:
        code = "확인필요"  # 종류를 알 수 없으면 화면에 '규칙 미확인 서류' 경고가 뜨도록
    return f"{name}_QA_{code}" + (f"_{date}" if date else "") + ext


# 본문에 이 문구가 있으면 AI 판단과 관계없이 해당 서류명으로 고정 (위에서부터 우선)
CONTENT_FILENAME_RULES = [
    ("Submission Confirmation Letter",
     re.compile(r"IMM\s*5988|confirms\s+that\s+your\s+application\s+has\s+been\s+received"
                r"|authori[sz]ed\s+to\s+continue\s+(working|studying).{0,120}until\s+a\s+decision", re.I | re.S)),
]

def crm_pages_text(global_pages, page_indices, max_chars=6000):
    """묶인 페이지들의 글자 (PDF 텍스트 / Word 본문). 스캔본은 글자가 없으므로 빈 문자열."""
    out, cache = [], {}
    for p in global_pages:
        if p["global_idx"] not in page_indices:
            continue
        try:
            if "pdf" in p["mime_type"].lower():
                key = id(p["file_bytes"])
                if key not in cache:
                    cache[key] = fitz.open(stream=p["file_bytes"], filetype="pdf")
                out.append(cache[key].load_page(p["pdf_page_idx"]).get_text("text"))
            elif p.get("word_text"):
                out.append(p["word_text"])
        except Exception:
            pass
        if sum(len(x) for x in out) > max_chars:
            break
    for d in cache.values():
        d.close()
    return "\n".join(out)[:max_chars]

def fix_filename_by_content(filename, text):
    """'정미_WP_2026.12.11.pdf' + (IMM 5988 본문) → '정미_Submission Confirmation Letter.pdf'"""
    if not filename or not text:
        return filename
    for doc_name, pat in CONTENT_FILENAME_RULES:
        if pat.search(text):
            if doc_name.lower() in filename.lower():
                return filename
            name = filename.split("_")[0].strip()
            ext = os.path.splitext(filename)[1] if re.search(r"\.(pdf|jpe?g|png|docx?)$", filename, re.I) else ""
            return f"{name}_{doc_name}{ext}"
    return filename


UNKNOWN_NAME_RE = re.compile(r"^(unknown|unkown|client|name|n\s*/?\s*a|미상|이름\s*미상|이름없음)(?=[_.]|$)", re.I)

def replace_unknown_name(filename, name):
    """'Unknown_Travel History.pdf' → '홍길동_Travel History.pdf'"""
    if not name:
        return filename
    return UNKNOWN_NAME_RE.sub(name.strip(), filename, count=1)

def ensure_extension(filename, mime):
    """확장자를 지웠으면 파일 형식에 맞게 다시 붙임."""
    filename = (filename or "").strip() or "Document"
    if re.search(r"\.(pdf|jpe?g|png|docx?)$", filename, re.I):
        return filename
    ext = {"application/pdf": ".pdf", "image/jpeg": ".jpg", "image/png": ".png",
           "application/msword": ".doc"}.get(mime, ".docx" if "word" in (mime or "") else ".pdf")
    return filename + ext


# ==========================================
# 5-0b. [메뉴 4] Word(.doc/.docx) → PDF 실제 변환
# ==========================================
# [수정] 기존에는 Word의 글자만 뽑아 빈 페이지 왼쪽 위에 찍어서, 서식·로고·줄바꿈이 사라지고
# 긴 줄은 오른쪽이 잘렸음 → LibreOffice로 원본 모양 그대로 PDF 변환.
# (Streamlit Cloud에서는 packages.txt에 libreoffice-writer 가 있어야 함. 없으면 아래 대체 방식 사용)
import shutil
import subprocess
import tempfile

def _find_soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")

@st.cache_data(show_spinner=False, max_entries=5, ttl=1800)  # 메모리 절약: 최근 5개만 30분 보관
def word_to_pdf_bytes(file_bytes, file_name):
    """Word → PDF. 반환: (pdf_bytes 또는 None, 방식 'libreoffice' | 'basic')"""
    soffice = _find_soffice()
    if soffice:
        try:
            with tempfile.TemporaryDirectory() as tmp:
                ext = os.path.splitext(file_name)[1].lower() or ".docx"
                src = os.path.join(tmp, "input" + ext)
                with open(src, "wb") as f:
                    f.write(file_bytes)
                profile = "file://" + os.path.join(tmp, "lo_profile")  # 동시 실행 시 프로필 잠김 방지
                subprocess.run(
                    [soffice, f"-env:UserInstallation={profile}", "--headless", "--norestore",
                     "--convert-to", "pdf", "--outdir", tmp, src],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120,
                    env={**os.environ, "HOME": tmp})
                out = os.path.join(tmp, "input.pdf")
                if os.path.exists(out) and os.path.getsize(out) > 0:
                    with open(out, "rb") as f:
                        return f.read(), "libreoffice"
        except Exception:
            pass
    # 대체 방식: 문단·글머리표·굵게·표를 살려 자동 줄바꿈되는 PDF로 (로고 등 그림은 빠짐)
    try:
        return _docx_to_pdf_basic(file_bytes), "basic"
    except Exception:
        return None, "failed"

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"

def _docx_images(element, part):
    """요소 안의 그림들: [(이미지 bytes, 너비pt, 높이pt, 떠있는그림여부)]"""
    out = []
    for drawing in element.iter(_W + "drawing"):
        blip = next(drawing.iter(_A + "blip"), None)
        if blip is None:
            continue
        rid = blip.get(_R + "embed")
        try:
            blob = part.related_parts[rid].blob
        except Exception:
            continue
        ext = next(drawing.iter(_WP + "extent"), None)
        w = int(ext.get("cx")) / 12700 if ext is not None else 100
        h = int(ext.get("cy")) / 12700 if ext is not None else 60
        floating = next(drawing.iter(_WP + "anchor"), None) is not None
        out.append((blob, w, h, floating))
    return out

def _docx_to_pdf_basic(file_bytes):
    """
    LibreOffice가 없을 때의 대체 변환.
    문단·글머리표·굵게·표·본문 그림(서명 등) + 머리글(회사명·주소·로고)·바닥글을 살림.
    """
    import html as _html
    from docx.text.paragraph import Paragraph as _Para
    from docx.table import Table as _Table
    d = docx.Document(io.BytesIO(file_bytes))
    archive = fitz.Archive()
    img_no = [0]

    def add_img(blob, w, h):
        img_no[0] += 1
        name = f"img{img_no[0]}"
        try:
            pil = Image.open(io.BytesIO(blob)).convert("RGB")
            b = io.BytesIO(); pil.save(b, format="PNG"); blob = b.getvalue()
        except Exception:
            pass
        archive.add((blob, name + ".png"))
        return f"<img src='{name}.png' width='{min(w, 468):.0f}' height='{h * min(1, 468 / max(w, 1)):.0f}'/>"

    def para_html(p, part):
        out = ""
        for r in p.runs:
            for blob, w, h, _fl in _docx_images(r._element, part):
                out += add_img(blob, w, h)
            t = _html.escape(r.text)
            if not t:
                continue
            if r.bold:
                t = f"<b>{t}</b>"
            if r.italic:
                t = f"<i>{t}</i>"
            if r.underline:
                t = f"<u>{t}</u>"
            out += t
        return out or _html.escape(p.text)

    parts = []
    for child in d.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            p = _Para(child, d)
            txt = para_html(p, d.part)
            style = (p.style.name or "").lower() if p.style is not None else ""
            is_list = "list" in style or child.find(".//" + _W + "numPr") is not None
            align = {1: "center", 2: "right", 3: "justify"}.get(int(p.alignment) if p.alignment is not None else 0, "left")
            if is_list:
                if txt.strip():  # 빈 글머리표는 건너뜀
                    parts.append(f"<ul><li>{txt}</li></ul>")
            elif style.startswith("heading"):
                parts.append(f"<h3 style='text-align:{align}'>{txt}</h3>")
            else:
                parts.append(f"<p style='text-align:{align}'>{txt or '&nbsp;'}</p>")
        elif tag == "tbl":
            t = _Table(child, d)
            rows = "".join("<tr>" + "".join(f"<td>{_html.escape(c.text)}</td>" for c in r.cells) + "</tr>" for r in t.rows)
            parts.append(f"<table border='1' cellspacing='0' cellpadding='3'>{rows}</table>")

    # 머리글/바닥글 (모든 페이지 공통)
    sec = d.sections[0]
    head_lines, head_imgs, foot_lines = [], [], []
    try:
        hdr = sec.header
        head_lines = [p.text.replace("\t", " ").strip() for p in hdr.paragraphs if p.text.strip()]
        head_imgs = _docx_images(hdr._element, hdr.part)
    except Exception:
        pass
    try:
        ftr = sec.footer
        foot_lines = [p.text.replace("\t", " ").strip() for p in ftr.paragraphs if p.text.strip()]
    except Exception:
        pass

    mediabox = fitz.paper_rect("letter")
    logo_h = max([min(h * min(1, 130 / max(w, 1)), 90) for _, w, h, _ in head_imgs] + [0])
    head_h = max(len(head_lines) * 13, logo_h) + (14 if (head_lines or head_imgs) else 0)
    foot_h = len(foot_lines) * 12 + (10 if foot_lines else 0)
    where = fitz.Rect(54, 40 + head_h, mediabox.width - 54, mediabox.height - 40 - foot_h)

    css = ("* {font-family: sans-serif; font-size: 10.5pt;} body {margin: 0; padding: 0;} "
           "p {margin: 0 0 6px 0;} ul {margin: 0 0 2px 0;} td {font-size: 9.5pt;}")
    story = fitz.Story(html="".join(parts), user_css=css, archive=archive)
    buf = io.BytesIO()
    writer = fitz.DocumentWriter(buf)
    more = True
    while more:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
    writer.close()

    if not (head_lines or head_imgs or foot_lines):
        return buf.getvalue()
    out = fitz.open(stream=buf.getvalue(), filetype="pdf")
    for page in out:
        y = 40
        for line in head_lines:
            page.insert_text((54, y + 10), line, fontsize=10, fontname="helv")
            y += 13
        x_right = mediabox.width - 54
        for blob, w, h, _fl in head_imgs[:2]:
            scale = min(1, 130 / max(w, 1), 90 / max(h, 1))
            iw, ih = w * scale, h * scale
            try:
                page.insert_image(fitz.Rect(x_right - iw, 36, x_right, 36 + ih), stream=blob)
            except Exception:
                pass
            x_right -= iw + 8
        fy = mediabox.height - 40 - foot_h + 14
        for line in foot_lines:
            page.insert_text((54, fy), line, fontsize=8.5, fontname="helv")
            fy += 12
    res = out.tobytes(deflate=True, garbage=3)
    out.close()
    return res


# ==========================================
# 5-1. [메뉴 4] 페이지 수 제한 완화 도우미
# ==========================================
# [수정] 기존 40장 제한 → 200장.
# 모든 페이지를 AI에 '한 번에' 보내야 서류 묶기(여권+스탬프, 은행내역 여러 장 등)가 정확하므로
# 요청을 나누지 않고, 장수가 많을수록 미리보기 이미지를 작게 만들어 요청 용량 한도 안에 맞춤.
CRM_MAX_PAGES = 200
# AI '생각 단계' 길이: "low" = 빠름. 분류·회전 정확도가 떨어진다 싶으면 None(모델 기본값, 느림)으로 바꾸세요.
CRM_THINKING_LEVEL = "low"
CRM_PAYLOAD_LIMIT = 15 * 1024 * 1024  # AI 요청 한 번의 이미지 총량 목표 (한도 약 20MB보다 여유 있게)

def count_total_pages(files):
    total = 0
    for f in files:
        name = f.name.lower()
        if name.endswith(".pdf") or "pdf" in (f.type or "").lower():
            try:
                d = fitz.open(stream=f.getvalue(), filetype="pdf")
                total += len(d)
                d.close()
            except Exception:
                total += 1
        else:
            total += 1
    return total

def crm_preview_settings(total_pages):
    """(PDF 확대 배율, JPEG 품질, 이미지 최대 변 길이) — 장수가 많을수록 작게."""
    if total_pages <= 40:
        return 1.2, 60, 1200   # 기존과 동일
    if total_pages <= 80:
        return 1.1, 55, 1100
    if total_pages <= 140:
        return 1.0, 50, 1000
    return 0.9, 45, 900

def shrink_previews_to_fit(pages, limit=CRM_PAYLOAD_LIMIT):
    """미리보기 총 용량이 한도를 넘으면 전체를 비율대로 줄여서 다시 저장."""
    total = sum(len(p["preview_bytes"]) for p in pages)
    tries = 0
    while total > limit and tries < 3:
        scale = (limit / total) ** 0.5 * 0.9
        for p in pages:
            img = Image.open(io.BytesIO(p["preview_bytes"]))
            img = img.resize((max(1, int(img.width * scale)), max(1, int(img.height * scale))), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            img.convert("RGB").save(buf, format="JPEG", quality=45)
            p["preview_bytes"] = buf.getvalue()
        total = sum(len(p["preview_bytes"]) for p in pages)
        tries += 1
    return total


# ==========================================
# 5-2. [메뉴 5] 질문지 기존 정보 기입 엔진
# ==========================================
def qa_read_word_document_text(file_bytes, file_name=""):
    if not DOCX_AVAILABLE:
        return ""
    try:
        doc_obj = docx.Document(io.BytesIO(file_bytes))
        text_list = [p.text for p in doc_obj.paragraphs if p.text.strip()]
        for table in doc_obj.tables:
            for row in table.rows:
                seen = set()
                cells = []
                for cell in row.cells:  # 병합 셀 중복 제거
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    if cell.text.strip():
                        cells.append(cell.text.strip())
                if cells:
                    text_list.append(" | ".join(cells))
        return clean_text("\n".join(text_list))
    except Exception:
        return ""


def image_bytes_to_jpeg_part(file_bytes, max_dim=2000):
    """[수정] HEIC/PNG 등 이미지를 Gemini가 확실히 읽는 JPEG로 변환 (EXIF 회전 보정)."""
    img = open_image_small(file_bytes, max_dim)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85)
    return {"mime_type": "image/jpeg", "data": buf.getvalue()}


# ------------------------------------------
# 1-1. 대상 PDF 폼 필드 목록 추출 (고유 키 부여)
# ------------------------------------------
BUTTON_TYPES = (fitz.PDF_WIDGET_TYPE_CHECKBOX, fitz.PDF_WIDGET_TYPE_RADIOBUTTON)
CHOICE_TYPES = (fitz.PDF_WIDGET_TYPE_COMBOBOX, fitz.PDF_WIDGET_TYPE_LISTBOX)

def _safe_on_state(w):
    try:
        s = w.on_state()
        if s and str(s).lower() != "off":
            return str(s)
    except Exception:
        pass
    return None

# 질문지 안의 '구역 제목' 패턴
SECTION_HEADER_RE = re.compile(
    r"(개인\s*정보|가족\s*관계\s*정보|personal\s+(information|details)|family\s+(information|members)|background\s+information)",
    re.IGNORECASE)
# '누구에 대한 구역인지'를 정하는 제목: 사람을 가리키는 단어로 시작해야 함
# (예: '[ SPOUSE - BACKGROUND INFORMATION ]', '배우자의 개인 정보', '자녀(1)의 개인 정보', '[ DEPENDANT CHILD 1 ]')
# '[ Required for Applicants Aged 18 or Older ]'처럼 중간에 단어가 섞인 제목은 사람 구역으로 보지 않음
PERSON_HEADER_RE = re.compile(
    r"^[\[\(\s]*(main\s+applicant|principal\s+applicant|applicant|spouse|common[\s-]*law\s+partner|partner|"
    r"dependa?e?nt\s+child|child|신청자|주\s*신청자|배우자|자녀)", re.IGNORECASE)

def _person_from_text(t):
    t = (t or "").lower()
    m = re.search(r"자녀\s*\(?(\d+)\)?|child\s*\(?(\d+)\)?", t)
    if m:
        return f"CHILD {m.group(1) or m.group(2)}"
    if re.match(r"^[\[\(\s]*(자녀|dependa?e?nt|child)", t):
        return "CHILD"
    if re.match(r"^[\[\(\s]*(배우자|spouse|common[\s-]*law|partner)", t):
        return "SPOUSE"
    return "MAIN APPLICANT"

def detect_sections(doc):
    """
    구역 제목 위치 목록 [(page, y, 제목, 사람 또는 None)].
    - 사람 제목(신청자/배우자/자녀)은 이후 칸들의 '누구' 를 바꿈
    - 일반 제목([ TRAVEL HISTORY ], [ FAMILY INFORMATION ] 등)은 구역 이름만 바꾸고 '누구'는 유지
    """
    headers = []
    for p_idx, page in enumerate(doc):
        for b in page.get_text("blocks"):
            first_line = clean_text((b[4] or "").strip().split("\n")[0].strip())
            if not first_line or len(first_line) > 80:
                continue
            is_person = bool(PERSON_HEADER_RE.search(first_line)) and (
                SECTION_HEADER_RE.search(first_line) or first_line.lstrip().startswith("[")
                or re.search(r"정보|information|details", first_line, re.I))
            is_general = bool(SECTION_HEADER_RE.search(first_line)) or bool(re.match(r"^\[\s*[A-Z][A-Z &/-]{3,}\s*\]", first_line))
            if is_person or is_general:
                title = re.split(r"\s+[-–]\s+If applicable|\(\*|\s+-\s+모든", first_line)[0].strip()
                headers.append((p_idx, b[1], title, _person_from_text(first_line) if is_person else None))
    headers.sort(key=lambda h: (h[0], h[1]))
    return headers

def person_for_section(title):
    """(구버전 호환) 제목 하나로 사람 판단."""
    t = (title or "")
    m0 = SECTION_HEADER_RE.search(t)
    if m0:
        t = t[:m0.start()]
    return _person_from_text(t)

def person_for(headers, page_idx, y):
    person = "MAIN APPLICANT"
    for hp, hy, title, who in headers:
        if hp < page_idx or (hp == page_idx and hy <= y + 2):
            if who:
                person = who
        else:
            break
    return person

def section_for(headers, page_idx, y):
    current = ""
    for hp, hy, title, who in headers:
        if hp < page_idx or (hp == page_idx and hy <= y + 2):
            current = title
        else:
            break
    return current

# ------------------------------------------
# 1-1a. '현재 정보' 칸 (손님이 직접 최신으로 작성) → 항상 비워둠
# ------------------------------------------
CURRENT_ADDRESS_RE = re.compile(
    r"current\s+(residential\s+|home\s+)?address|residential\s+address|present\s+address|home\s+address",
    re.IGNORECASE)
# 한글 라벨은 글자 사이가 띄어진 PDF가 있어 공백을 모두 지우고 비교 (예: '현재 거 주지 주소')
CURRENT_ADDRESS_KO_RE = re.compile(r"현재(거주지|집주소|거주하는곳|사는곳)")

def _is_current_address_label(text):
    if not text:
        return False
    if re.search(r"사망|deceased|date\s*/\s*city|provide\s+date", text, re.I):  # 가족표 주소 ('사망 시…', 'if deceased…')는 제외
        return False
    return bool(CURRENT_ADDRESS_RE.search(text) or CURRENT_ADDRESS_KO_RE.search(re.sub(r"\s+", "", text)))
RECENT_ENTRY_PHRASES = ["가장 최근 입국", "최근 입국", "가장 최근에 들어온", "최근에 들어온", "최근 들어온",
                        "most recent entry", "last entry", "latest entry", "most recent arrival"]
FIRST_ENTRY_PHRASES = ["최초 입국", "처음 입국", "처음 들어온", "최초로 들어온",
                       "first entry", "original entry", "first arrival"]

def mark_always_blank(doc, fields):
    """
    현재 거주지 주소, 캐나다 가장 최근 입국 정보 칸에 always_blank 표시.
    - 주소: 칸 왼쪽 라벨/툴팁이 '현재 거주지 주소' 등인 칸 (가족표의 '현재 주소'는 제외)
    - 최근 입국: 칸 위쪽 100pt 안의 제목 중 가로로 가장 가까운 것이 '최근 입국'인 칸
    """
    phrase_cache = {}
    def phrases_on(p_idx):
        if p_idx not in phrase_cache:
            page = doc[p_idx]
            found = []
            # 단어 단위로 문구 찾기 (일부 PDF는 글자 검색 위치가 틀어져 있어 search_for를 쓰지 않음)
            words = page.get_text("words")
            lines = {}
            for w in words:
                lines.setdefault((w[5], w[6]), []).append(w)  # (block, line)
            for kind, plist in (("recent", RECENT_ENTRY_PHRASES), ("first", FIRST_ENTRY_PHRASES)):
                seen_rects = []
                targets = [re.sub(r"\s+", "", ph.lower()) for ph in plist]
                for lw in lines.values():
                    lw.sort(key=lambda w: w[0])
                    for i in range(len(lw)):
                        acc = ""
                        for j in range(i, len(lw)):
                            acc += lw[j][4].lower()
                            hit = next((t for t in targets if acc.startswith(t) or acc == t), None)
                            if hit:
                                r = fitz.Rect(lw[i][:4])
                                for k in range(i, j + 1):
                                    r |= fitz.Rect(lw[k][:4])
                                if not any(r.intersects(x) for x in seen_rects):
                                    seen_rects.append(r)
                                    found.append((kind, r))
                                break
                            if not any(t.startswith(acc) for t in targets):
                                break
            phrase_cache[p_idx] = found
        return phrase_cache[p_idx]

    for f in fields:
        if f["type"] != fitz.PDF_WIDGET_TYPE_TEXT:
            continue
        # [수정] 가족 정보 표 안의 칸(가족들의 주소·이름 등)은 '현재 거주지 주소 비우기' 대상이 아님
        if re.search(r"family|가족", f.get("section") or "", re.I):
            continue
        page = doc[f["page"]]
        x0, y0, x1, y1 = f["rect"]
        left = " ".join(page.get_text("text", clip=fitz.Rect(max(0, x0 - 220), y0 - 1, x0, y1 + 1)).split())
        if (_is_current_address_label(f.get("printed_label") or "") or _is_current_address_label(left)
                or _is_current_address_label(f.get("label") or "")):
            f["always_blank"] = "현재 거주지 주소"
            continue
        cx = (x0 + x1) / 2
        above = [(kind, r) for kind, r in phrases_on(f["page"]) if r.y0 <= y0 + 2 and y0 - r.y1 < 100]  # 위쪽 또는 같은 높이 라벨
        if not above:
            continue
        # 바로 위 제목 줄을 먼저 고르고, 그 줄 안에서 가로로 가장 가까운 제목을 선택
        closest_y = max(r.y1 for _, r in above)
        same_row = [(abs(cx - (r.x0 + r.x1) / 2), kind) for kind, r in above if closest_y - r.y1 <= 6]
        if min(same_row)[1] == "recent":
            f["always_blank"] = "가장 최근 입국 정보"

    # 현재 주소 바로 옆/아래의 '우편번호'만 있는 칸도 현재 주소의 일부 → 비움
    addr = [f for f in fields if f.get("always_blank") == "현재 거주지 주소"]
    for f in fields:
        if f.get("always_blank") or f["type"] != fitz.PDF_WIDGET_TYPE_TEXT:
            continue
        lab = " ".join(x for x in (f.get("printed_label"), f.get("label")) if x)
        if not re.search(r"우\s*편\s*번\s*호|postal|zip", lab, re.I):
            continue
        for a in addr:
            if a["page"] != f["page"]:
                continue
            ax0, ay0, ax1, ay1 = a["rect"]
            fx0, fy0, fx1, fy1 = f["rect"]
            same_row = fy0 < ay1 - 2 and fy1 > ay0 + 2
            just_below = 0 <= fy0 - ay1 < 30 and fx0 < ax1 and fx1 > ax0
            if same_row or just_below:
                f["always_blank"] = "현재 거주지 주소"
                break

def compute_printed_labels(doc, fields):
    """
    [수정] 각 칸에 '인쇄된 질문 라벨'을 정확히 하나 찾음.
    - 같은 줄 왼쪽 라벨 (단, 왼쪽에 다른 칸이 있으면 그 칸 오른쪽 글자만)
    - 왼쪽에 없으면 바로 위 라벨 (위에 다른 칸이 있으면 그 칸 아래 글자만)
    칸 내부 이름(예: 'Telephone')이 잘못 붙어 있어도, 실제 화면의 라벨로 판단하게 하기 위함.
    """
    by_page = {}
    for f in fields:
        by_page.setdefault(f["page"], []).append(f)
    for p_idx, flist in by_page.items():
        page = doc[p_idx]
        words = page.get_text("words")
        rects = [f["rect"] for f in flist]
        for f in flist:
            if f["type"] in BUTTON_TYPES:
                f["printed_label"] = ""
                f["label_side"] = ""
                continue
            x0, y0, x1, y1 = f["rect"]
            # 왼쪽 막는 칸
            block_x = max([r[2] for r in rects if r[2] <= x0 + 1 and r[1] < y1 - 2 and r[3] > y0 + 2 and r != f["rect"]] + [x0 - 260])
            left = [w for w in words if w[2] <= x0 + 2 and w[0] >= block_x - 1
                    and y0 - 2 <= (w[1] + w[3]) / 2 <= y1 + 2]
            label = " ".join(w[4] for w in sorted(left, key=lambda w: (round(w[1] / 3), w[0])))
            f["label_side"] = "left" if label.strip() else ""
            if not label.strip():
                block_y = max([r[3] for r in rects if r[3] <= y0 + 1 and r[0] < x1 - 2 and r[2] > x0 + 2 and r != f["rect"]] + [y0 - 40])

                def is_left_label_of_other(w):
                    # 이 글자 오른쪽 같은 줄에 다른 칸이 있으면 → 그 칸의 라벨이므로 빌려오지 않음
                    cy = (w[1] + w[3]) / 2
                    return any(r != f["rect"] and r[1] - 2 <= cy <= r[3] + 2 and r[0] >= w[2] - 2 for r in rects)
                above = [w for w in words if w[3] <= y0 + 2 and w[1] >= block_y - 1
                         and x0 - 4 <= (w[0] + w[2]) / 2 <= x1 + 4 and not is_left_label_of_other(w)]
                label = " ".join(w[4] for w in sorted(above, key=lambda w: (round(w[1] / 3), w[0])))
            f["printed_label"] = clean_text(label.strip())[:120]
        # 라벨이 없는 칸은 같은 세로줄(열) 위쪽 칸의 라벨(열 제목)을 물려받음 — 가족 표 2번째 줄부터 등
        for f in sorted(flist, key=lambda f: f["rect"][1]):
            if f["type"] in BUTTON_TYPES or f.get("printed_label"):
                continue
            x0, y0, x1, y1 = f["rect"]
            col = [g for g in flist if g is not f and g.get("printed_label") and g["rect"][3] <= y0 + 1
                   and abs(g["rect"][0] - x0) <= 6 and abs(g["rect"][2] - x1) <= 12]
            if col:
                f["printed_label"] = max(col, key=lambda g: g["rect"][1])["printed_label"]
                f["label_side"] = "column"

def extract_pdf_form_fields(pdf_bytes):
    """
    [핵심 수정] 같은 이름을 공유하는 라디오/체크박스(예: Yes·No 한 그룹)는
    이름만으로는 어느 버튼인지 구분할 수 없어, 기존 코드는 그룹의 '모든' 버튼을 켰고
    결국 마지막 버튼(주로 'No')이 선택되는 반대 결과가 나왔습니다.
    → 버튼마다 '이름 [상태값]' 형태의 고유 키를 부여해 AI가 정확히 하나만 고르게 합니다.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    headers = detect_sections(doc)
    raw = []
    name_counts = {}
    for p_idx, page in enumerate(doc):
        for w in page.widgets():
            if w.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE:
                continue
            r = w.rect
            clip = fitz.Rect(max(0, r.x0 - 120), max(0, r.y0 - 20),
                             min(page.rect.width, r.x1 + 60), min(page.rect.height, r.y1 + 20))
            nearby = clean_text(" ".join(page.get_text("text", clip=clip).split())[:160])
            opt_label = ""
            if w.field_type in BUTTON_TYPES:
                # 버튼 바로 오른쪽/왼쪽 글자 = 해당 선택지 이름 (Yes/No 구분용)
                right = clean_text(" ".join(page.get_text("text", clip=fitz.Rect(r.x1, r.y0 - 2, r.x1 + 45, r.y1 + 2)).split()))
                left = clean_text(" ".join(page.get_text("text", clip=fitz.Rect(max(0, r.x0 - 30), r.y0 - 2, r.x0, r.y1 + 2)).split()))
                right_word = right.split()[0] if right.split() else ""
                left_word = left.split()[-1] if left.split() else ""
                # 선택지 글자는 '칸에 바짝 붙은 쪽' 글자 (◯ 기혼 처럼 오른쪽이 보통, YES ◯ 처럼 왼쪽인 양식도 있음)
                cy = (r.y0 + r.y1) / 2
                line_words = [x for x in page.get_text("words") if x[1] - 2 <= cy <= x[3] + 2]
                R = min(((x[0] - r.x1, x[4]) for x in line_words if x[0] >= r.x1 - 1), default=None)
                L = min(((r.x0 - x[2], x[4]) for x in line_words if x[2] <= r.x0 + 1), default=None)
                if R and R[0] <= 16 and (not L or L[0] >= 2 * max(R[0], 1)):
                    opt_label = clean_text(R[1])
                elif L and L[0] <= 16 and (not R or R[0] >= 2 * max(L[0], 1)):
                    opt_label = clean_text(L[1])
                if opt_label:
                    nearby = f"{nearby} || THIS OPTION'S LABEL: {opt_label}"
                else:
                    nearby = f"{nearby} || THIS OPTION'S LABEL is unclear — text right after the box: {right_word or '?'}, text right before: {left_word or '?'}"
            info = {
                "name": w.field_name or "",
                "label": clean_text((w.field_label or "").strip()),
                "type": w.field_type,
                "type_str": w.field_type_string,
                "on_state": _safe_on_state(w) if w.field_type in BUTTON_TYPES else None,
                "choices": [clean_text(c if isinstance(c, str) else c[-1]) for c in (w.choice_values or [])] if w.field_type in CHOICE_TYPES else [],
                "nearby": nearby,
                "opt_label": opt_label if w.field_type in BUTTON_TYPES else "",
                "section": section_for(headers, p_idx, r.y0),
                "person": person_for(headers, p_idx, r.y0),
                "page": p_idx,
                "xref": w.xref,
                "rect": (r.x0, r.y0, r.x1, r.y1),
                "current": w.field_value,
            }
            raw.append(info)
            if w.field_type in BUTTON_TYPES:
                name_counts[info["name"]] = name_counts.get(info["name"], 0) + 1

    # 고유 키 부여
    fields, used = [], set()
    btn_index = {}
    for f in raw:
        # 칸 이름에 깨진 글자가 있어도 AI가 돌려준 키와 맞도록 정리된 이름을 키로 사용 (채우기는 xref로 함)
        key = clean_text(f["name"])
        if f["type"] in BUTTON_TYPES and name_counts.get(f["name"], 0) > 1:
            btn_index[f["name"]] = btn_index.get(f["name"], 0) + 1
            # [수정] 내부 값이 'Filter'·'1'처럼 헷갈리는 질문지가 있어(NO 칸의 값이 '1'),
            # 화면에 보이는 선택지 글자(예: 기혼, YES, NO)를 칸 이름에 씀 — 같은 질문 안에서 글자가 겹치면 내부 값 사용
            same_group_labels = [x.get("opt_label") for x in raw if x["name"] == f["name"] and x["type"] in BUTTON_TYPES]
            ol = f.get("opt_label") or ""
            if ol and len(ol) <= 25 and same_group_labels.count(ol) == 1:
                suffix = clean_text(ol)
            else:
                suffix = clean_text(f["on_state"] or f"#{btn_index[f['name']]}")
            key = f"{key} [{suffix}]"
        if f["type"] not in BUTTON_TYPES and key in used:
            # 같은 이름의 텍스트 필드는 값이 공유되므로 한 번만 노출
            f["key"] = key
            f["duplicate"] = True
            fields.append(f)
            continue
        base, n = key, 2
        while key in used:
            key = f"{base} ({n})"
            n += 1
        used.add(key)
        f["key"] = key
        f["duplicate"] = False
        fields.append(f)

    compute_printed_labels(doc, fields)
    mark_always_blank(doc, fields)

    xfa = False
    try:
        cat = doc.pdf_catalog()
        af = doc.xref_get_key(cat, "AcroForm")
        if af[0] == "xref":
            af_xref = int(af[1].split()[0])
            xfa = doc.xref_get_key(af_xref, "XFA")[0] != "null"
        elif af[0] == "dict":
            xfa = "/XFA" in af[1]
    except Exception:
        pass
    doc.close()
    return fields, xfa

# ------------------------------------------
# 1-1b. 표(경력·학력·주소·여행 등) 자동 인식
# ------------------------------------------
def _has_header_above(page, row):
    """다음 페이지 첫 행 바로 위에 열 제목(글자)이 있으면 = 이어지는 표가 아니라 새 표 (예: 학력표 → 다음 장 직장표)."""
    try:
        return len(page.get_text("words", clip=fitz.Rect(0, max(0, row["y0"] - 34), page.rect.width, row["y0"] - 1))) >= 2
    except Exception:
        return False

def _row_is_current(page, row):
    """
    행에 'Current/Present/현재'가 인쇄돼 있으면 현재 행.
    - 'C u r r e n t'처럼 글자가 한 자씩 떨어져 인쇄된 양식도 인식 (공백 제거 후 검사)
    - 칸 안에 이미 적힌 값은 제외 (인쇄된 글자만 봄)
    - 칸 이름이 대부분 'current'로 시작하는 행도 현재 행
    """
    keys = [f["key"].lower() for f in row["fields"]]
    if sum(1 for k in keys if k.startswith("current")) >= max(2, len(keys) - 1):
        return True
    band = fitz.Rect(0, row["y0"] - 3, page.rect.width, row["y1"] + 3)
    rects = [fitz.Rect(f["rect"]) for f in row["fields"]]
    printed = []
    for w in page.get_text("words", clip=band):
        c = fitz.Point((w[0] + w[2]) / 2, (w[1] + w[3]) / 2)
        if not any(rc.contains(c) for rc in rects):
            printed.append(w)
    printed.sort(key=lambda w: w[0])
    txt = "".join(w[4] for w in printed).lower()
    return bool(re.search(r"current|present|현재", txt))

def detect_tables(pdf_bytes, fields):
    """
    위젯 위치로 표를 찾아 행/열 구조로 정리.
    - 같은 높이의 텍스트 칸 2개 이상 = 한 행, 열 위치가 같은 행이 3개 이상 이어지면 = 표 (페이지를 넘어가도 이어짐)
    - 행 안에 'Current'가 인쇄되어 있으면 그 행을 '현재 행'으로 표시
    → AI는 행 데이터만 돌려주고, 어느 칸에 넣을지는 코드가 정확히 계산합니다.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    cand = [f for f in fields if not f["duplicate"] and f["type"] == fitz.PDF_WIDGET_TYPE_TEXT]
    cand.sort(key=lambda f: (f["page"], f["rect"][1], f["rect"][0]))

    # 1) 행 묶기
    rows = []
    for f in cand:
        if rows and rows[-1]["page"] == f["page"] and abs(rows[-1]["y0"] - f["rect"][1]) <= 4:
            r = rows[-1]
            r["fields"].append(f)
            r["y1"] = max(r["y1"], f["rect"][3])
        else:
            rows.append({"page": f["page"], "y0": f["rect"][1], "y1": f["rect"][3], "fields": [f]})
    for r in rows:
        r["fields"].sort(key=lambda f: f["rect"][0])
        r["xs"] = [f["rect"][0] for f in r["fields"]]

    def compatible(a, b):
        matches = sum(1 for x in a["xs"] if any(abs(x - y) <= 8 for y in b["xs"]))
        return matches >= max(2, min(len(a["xs"]), len(b["xs"])) - 1)

    # 2) 연속 행 → 표
    groups, cur = [], []
    for i, r in enumerate(rows):
        ok = len(r["fields"]) >= 2
        if ok and cur:
            prev = cur[-1]
            same_page_next = prev["page"] == r["page"] and r["y0"] - prev["y1"] < 15
            next_page_top = (r["page"] == prev["page"] + 1 and rows[i - 1] is prev
                             and not _has_header_above(doc[r["page"]], r))
            if not ((same_page_next or next_page_top) and compatible(prev, r)):
                groups.append(cur)
                cur = []
        if ok:
            cur.append(r)
        else:
            if cur:
                groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)

    tables = []
    for g in groups:
        if len(g) < 3:
            continue
        # [수정] '라벨 | 칸 | 라벨 | 칸' 형태의 개인정보 칸 묶음은 표가 아님
        # (예: City of Birth [ ] Country of Birth [ ]) → 칸마다 왼쪽에 자기 라벨이 있으면 제외
        cells = [f for r in g for f in r["fields"]]
        labeled = sum(1 for f in cells if f.get("label_side") == "left"
                      and not re.fullmatch(r"\s*current\s*", f.get("printed_label") or "", re.I))
        if labeled >= len(cells) * 0.5:
            continue
        # 열 위치 모으기
        col_xs = []
        for r in g:
            for x in r["xs"]:
                if not any(abs(x - c) <= 8 for c in col_xs):
                    col_xs.append(x)
        col_xs.sort()
        first = g[0]
        page = doc[first["page"]]
        top = first["y0"]
        # 열 제목 (표 바로 위 32pt)
        col_names = []
        for ci, cx in enumerate(col_xs):
            x_end = col_xs[ci + 1] if ci + 1 < len(col_xs) else page.rect.width
            words = [w for w in page.get_text("words", clip=fitz.Rect(cx - 2, max(0, top - 34), x_end - 1, top - 1))]
            name = " ".join(w[4] for w in sorted(words, key=lambda w: (round(w[1]), w[0])))
            col_names.append(clean_text(name.strip()) or f"Column {ci + 1}")
        title_txt = clean_text(" ".join(page.get_text("text", clip=fitz.Rect(0, max(0, top - 110), page.rect.width, top - 34)).split()))
        # 행 구성 + Current 행 찾기
        t_rows, current_idx = [], None
        for ri, r in enumerate(g):
            cells = {}
            for f in r["fields"]:
                ci = min(range(len(col_xs)), key=lambda c: abs(col_xs[c] - f["rect"][0]))
                cells[ci] = f["key"]
            pg = doc[r["page"]]
            if current_idx is None and _row_is_current(pg, r):
                current_idx = ri
            t_rows.append(cells)
        to_col = next((i for i, n in enumerate(col_names) if re.match(r"\s*(to\b|까지)", n, re.I)), None)
        tables.append({
            "id": f"T{len(tables) + 1}",
            "page": first["page"],
            "person": first["fields"][0].get("person", "MAIN APPLICANT"),
            "section": first["fields"][0].get("section", ""),
            "title": title_txt[-160:],
            "columns": col_names,
            "rows": t_rows,
            "current_row": current_idx,
            "to_col": to_col,
        })
        for cells in t_rows:
            for k in cells.values():
                for f in fields:
                    if f["key"] == k:
                        f["table"] = tables[-1]["id"]
    doc.close()
    return tables

def format_table_catalog(tables):
    out = []
    for t in tables:
        cols = ", ".join(f'"c{i + 1}" = {n}' for i, n in enumerate(t["columns"]))
        cur = ("YES - the form has a pre-printed 'Current' row for the present job/residence"
               if t["current_row"] is not None else "no")
        out.append(f"TABLE {t['id']} | PERSON: {t['person']} | SECTION: {t['section'] or '-'} | PAGE: {t['page'] + 1} | "
                   f"ROWS: {len(t['rows'])} | CURRENT ROW: {cur}\n  TITLE/CONTEXT: {t['title']}\n  COLUMNS: {cols}")
    return "\n".join(out)

PRESENT_WORDS = {"present", "current", "now", "현재", "재직중", "재직 중", "ongoing", "to date", "-"}

def _is_present(v):
    return str(v or "").strip().lower() in PRESENT_WORDS

# ------------------------------------------
# 이전 질문지의 '현재 주소' → 새 질문지 주소 이력 맨 위에 추가 (이력에 없을 때만)
# ------------------------------------------
ADDRESS_COL_RE = re.compile(r"address|주소", re.I)
DATE_COL_RE = re.compile(r"from|to\b|date|period|year|month|yyyy|mm|기간|부터|까지|년|월|날짜", re.I)
_ADDR_ABBR = {
    "street": "st", "str": "st", "avenue": "ave", "av": "ave", "road": "rd", "drive": "dr", "boulevard": "blvd",
    "crescent": "cres", "court": "ct", "place": "pl", "lane": "ln", "highway": "hwy", "terrace": "terr",
    "parkway": "pkwy", "circle": "cir", "square": "sq", "north": "n", "south": "s", "east": "e", "west": "w",
    "apartment": "unit", "apt": "unit", "suite": "unit", "ste": "unit", "room": "unit", "rm": "unit", "ho": "unit",
}
# 비교에서 빼는 단어 (나라·주 이름 등 — 같은 도시면 누구나 겹침)
_ADDR_STOP = {"canada", "korea", "republic", "of", "the", "south", "s", "rok", "kr", "ca", "bc", "ab", "on", "qc", "mb",
              "sk", "ns", "nb", "nl", "pe", "yt", "nt", "nu", "british", "columbia", "alberta", "ontario", "quebec",
              "manitoba", "saskatchewan", "province", "unit", "and"}

def _addr_parts(text):
    """주소 → (단어 집합, 번지 숫자 집합, 호수 집합)."""
    s = (text or "").lower()
    s = re.sub(r"\b[a-z]\d[a-z]\s?\d[a-z]\d\b", " ", s)          # 캐나다 우편번호
    s = re.sub(r"(postal|zip)\s*code\s*[:#]?\s*\w+", " ", s)
    units = set()
    # '#5', 'unit 5', 'apt 5b', 'suite 1203', '1203호'
    for m in re.finditer(r"(?:#|\b(?:unit|apt|apartment|suite|ste|room|rm)\.?\s*#?)\s*([0-9]+[a-z]?)\b", s):
        units.add(m.group(1))
    for m in re.finditer(r"\b([0-9]+[a-z]?)\s*호", s):
        units.add(m.group(1))
    s = re.sub(r"(?:#|\b(?:unit|apt|apartment|suite|ste|room|rm)\.?\s*#?)\s*[0-9]+[a-z]?\b", " ", s)
    s = re.sub(r"\b[0-9]+[a-z]?\s*호", " ", s)
    # '1203-456 Main St' (캐나다식 호수-번지)
    m = re.search(r"\b([0-9]+[a-z]?)\s*-\s*([0-9]+)\s+[a-z]", s)
    if m:
        units.add(m.group(1))
        s = s[:m.start()] + " " + m.group(2) + s[m.end(2):]
    toks = re.findall(r"[a-z]+|[0-9]+|[가-힣]+", s)
    words, nums = set(), set()
    for t in toks:
        if t.isdigit():
            nums.add(t.lstrip("0") or "0")
            continue
        t = _ADDR_ABBR.get(t, t)
        if t not in _ADDR_STOP and len(t) > 1:
            words.add(t)
    return words, nums, units

def same_address(a, b):
    """같은 주소인지 판단: 줄임말·대소문자·띄어쓰기 무시, 호수가 둘 다 있는데 다르면 다른 주소."""
    wa, na, ua = _addr_parts(a)
    wb, nb, ub = _addr_parts(b)
    if not wa or not wb:
        return False
    if ua and ub and ua != ub:
        return False
    if na and nb and not (na <= nb or nb <= na):
        return False
    return len(wa & wb) / max(len(wa), len(wb)) >= 0.6

def merge_previous_current_address(tables, ai_tables, ai_current):
    """
    AI가 찾은 '이전 자료의 현재 주소'가 해당 주소 이력 표에 없으면 맨 위(진행 중 레코드)로 추가.
    반환: (새 ai_tables, 추가된 표 id 집합)
    """
    ai_tables = dict(ai_tables or {})
    added = set()
    if not isinstance(ai_current, dict):
        return ai_tables, added
    by_id = {t["id"]: t for t in tables}
    for tid, rec in ai_current.items():
        t = by_id.get(tid)
        if t is None or not isinstance(rec, dict):
            continue
        if not any(ADDRESS_COL_RE.search(n) for n in t["columns"]):
            continue  # 주소 칸이 있는 표(주소 이력)만 — 가족·거주국가 표 등은 건드리지 않음
        addr_cols = [ci for ci, n in enumerate(t["columns"]) if not DATE_COL_RE.search(n)] or list(range(len(t["columns"])))
        def addr_text(r):
            return " ".join(str(r.get(f"c{ci + 1}") or "") for ci in addr_cols).strip()
        cur_txt = addr_text(rec)
        if not cur_txt:
            continue
        records = [r for r in (ai_tables.get(tid) or []) if isinstance(r, dict)]
        if any(same_address(cur_txt, addr_text(r)) for r in records):
            continue  # 이미 이력에 있음 → 그대로
        new_rec = {k: v for k, v in rec.items() if re.fullmatch(r"c\d+", str(k))}
        if t.get("to_col") is not None:
            new_rec.pop(f"c{t['to_col'] + 1}", None)  # To는 비움 (아직 거주 중인지 모름)
        new_rec["is_current"] = True
        new_rec["_note"] = "이전 질문지 현재 주소"
        ai_tables[tid] = [new_rec] + records
        added.add(tid)
    return ai_tables, added

def place_table_records(tables, ai_tables):
    """
    AI가 준 표 데이터(최근→과거 순 레코드 목록)를 실제 칸에 배치.
    - 'Current' 행이 있는 표: Current 행은 항상 비워둠 (손님이 최신 정보로 직접 작성).
      이전 자료에서 '~ Current/Present'였던 레코드는 Current 바로 아래 행에 넣고 To 칸은 비움.
    - Current 행이 없는 표도 진행 중 레코드의 To 칸은 비움.
    - 중복 레코드 제거, 칸 수를 넘으면 넘친 개수 보고.
    반환: ({key: value}, {key: "표 설명"}, [경고])
    """
    values, labels, warns = {}, {}, []
    by_id = {t["id"]: t for t in tables}
    for tid, records in (ai_tables or {}).items():
        t = by_id.get(tid)
        if t is None or not isinstance(records, list):
            continue
        # 정리 + 중복 제거
        clean, seen = [], set()
        for rec in records:
            if not isinstance(rec, dict):
                continue
            vals = {}
            for ci in range(len(t["columns"])):
                v = rec.get(f"c{ci + 1}")
                if v is not None and str(v).strip():
                    vals[ci] = str(v).strip()
            if not vals:
                continue
            sig = tuple(sorted((k, v.lower()) for k, v in vals.items()))
            if sig in seen:
                continue
            seen.add(sig)
            is_cur = bool(rec.get("is_current")) or (t["to_col"] is not None and _is_present(vals.get(t["to_col"])))
            clean.append((is_cur, vals, rec.get("_note") or ""))

        n_rows = len(t["rows"])
        ci_row = t["current_row"]
        order = []  # (row_index, vals)
        # 진행 중 레코드는 To 칸 비우기 ('Present', 'Current' 등 제거)
        prepared = []
        for is_cur, vals, note in clean:
            if t["to_col"] is not None and (is_cur or _is_present(vals.get(t["to_col"]))):
                vals = {ci: v for ci, v in vals.items() if ci != t["to_col"]}
            prepared.append((is_cur, vals, note))
        # 진행 중이던 레코드가 맨 위 (최근 순)
        prepared.sort(key=lambda x: not x[0])
        start = (ci_row + 1) if ci_row is not None else 0
        order = [(start + i, v, note) for i, (_, v, note) in enumerate(prepared)]

        overflow = 0
        for ri, vals, note in order:
            if ri >= n_rows:
                overflow += 1
                continue
            cells = t["rows"][ri]
            for ci, v in vals.items():
                key = cells.get(ci)
                if key is None:
                    # Current 행의 'To' 칸처럼 칸 자체가 없는 경우 (인쇄된 Current) → 건너뜀
                    continue
                values[key] = v
                labels[key] = f"[{t['id']}] {ri + 1}행 · {t['columns'][ci][:20]}" + (f" ({note})" if note else "")
        if overflow:
            warns.append(f"표 {t['id']} ({t['title'][-30:]}): 칸이 부족해 {overflow}개 항목을 넣지 못했습니다. 별도 Word 파일로 정리해 주세요.")
    return values, labels, warns

def format_field_catalog(fields):
    lines = []
    for f in fields:
        if f["duplicate"] or f.get("table") or f.get("always_blank"):
            continue
        kind = {fitz.PDF_WIDGET_TYPE_CHECKBOX: "CHECKBOX",
                fitz.PDF_WIDGET_TYPE_RADIOBUTTON: "RADIO"}.get(f["type"], f["type_str"].upper())
        line = f"KEY: {json.dumps(f['key'], ensure_ascii=False)} | PERSON: {f.get('person', 'MAIN APPLICANT')} | SECTION: {f.get('section') or '-'} | TYPE: {kind} | PAGE: {f['page'] + 1}"
        if f.get("printed_label"):
            line += f" | PRINTED LABEL: {f['printed_label']}"
        if f["label"]:
            line += f" | TOOLTIP: {f['label'][:120]}"
        line += f" | NEARBY TEXT: {f['nearby']}"
        if f["choices"]:
            line += f" | ALLOWED VALUES: {f['choices']}"
        lines.append(line)
    return "\n".join(lines)

# ------------------------------------------
# 1-2. 손님 자료 → Gemini 입력 변환
# ------------------------------------------
def qa_prepare_document_for_gemini(file_bytes, mime_type, file_name="", max_chars=35000):
    ext = os.path.splitext(file_name)[1].lower() if file_name else ""
    mime_type = (mime_type or "").lower()
    header = f"\n--- [Document: {file_name}] ---\n"

    if ext == ".doc" or mime_type == "application/msword":
        # [수정] 구형 .doc는 python-docx로 못 읽고, Gemini도 받지 못해 전체 분석이 실패했음
        return [], f"{file_name}: 구형 .doc 형식은 읽을 수 없습니다. Word에서 .docx 또는 PDF로 저장 후 올려주세요."

    if "word" in mime_type or ext == ".docx":
        word_text = qa_read_word_document_text(file_bytes, file_name)
        if word_text:
            return [header + word_text[:max_chars] + "\n"], None
        return [], f"{file_name}: Word 파일에서 텍스트를 읽지 못했습니다."

    if ext in IMAGE_EXTS or mime_type.startswith("image/"):
        try:
            return [header + "(image below)", image_bytes_to_jpeg_part(file_bytes)], None
        except Exception as e:
            return [], f"{file_name}: 이미지를 열 수 없습니다 ({e})."

    if "pdf" in mime_type or ext == ".pdf":
        try:
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            text = ""
            filled_pages = []
            for p_idx, page in enumerate(doc):
                text += page.get_text("text") + "\n"
                # [수정] 칸 내부 이름이 뒤죽박죽인 질문지가 있어(예: 생년월일 칸 이름이 '123'),
                # 칸 이름 대신 '화면에 보이는 줄 순서'대로 값을 묶어서 전달 (표의 열 제목 순서와 같음)
                vals = []
                for w in page.widgets():
                    v = w.field_value
                    if v and str(v).strip().lower() not in ("off", "") and w.field_type not in (
                            fitz.PDF_WIDGET_TYPE_CHECKBOX, fitz.PDF_WIDGET_TYPE_RADIOBUTTON):
                        vals.append((w.rect.y0, w.rect.x0, clean_text(str(v)).strip()))
                if vals:
                    filled_pages.append(p_idx)
                    vals.sort()
                    rows, cur, cur_y = [], [], None
                    for y, x, v in vals:
                        if cur and abs(y - cur_y) > 5:  # 5pt 이상 내려가면 다음 줄
                            rows.append(cur); cur = []
                        if not cur:
                            cur_y = y
                        cur.append((x, v))
                    if cur:
                        rows.append(cur)
                    text += f"[Filled answers on page {p_idx + 1}, one line per row, left → right]\n"
                    for r in rows:
                        text += "  " + " | ".join(v for _, v in sorted(r)) + "\n"
            if filled_pages:
                text += ("(Note: the internal field names of this form may be wrong — read each answer by its POSITION "
                         "on the page image, under the printed column header.)\n")

            # [수정] 텍스트가 조금만 있는 스캔본(예: 여권 스캔 + 워터마크 문구)도 이미지로 함께 보냄
            page_count = len(doc)
            avg_chars = len(text.strip()) / max(page_count, 1)
            parts = []
            if text.strip():
                parts.append(header + text[:max_chars] + "\n")
            if filled_pages and avg_chars >= 200:
                # 채워진 질문지는 페이지 이미지도 함께 (표를 눈으로 보듯 읽게)
                for p_idx in filled_pages[:12]:
                    pix = doc.load_page(p_idx).get_pixmap(matrix=fitz.Matrix(1.4, 1.4))
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=75)
                    parts.append(f"(page {p_idx + 1} image of {file_name})")
                    parts.append({"mime_type": "image/jpeg", "data": buf.getvalue()})
            if avg_chars < 200:
                if not parts:
                    parts.append(header + "(scanned pages below)")
                for p_idx in range(min(page_count, 10)):
                    # [수정] 스캔 손글씨를 잘 읽도록 페이지 크기와 상관없이 긴 변 2000px로 맞춤
                    # (작은 스캔은 900px밖에 안 돼 글자를 잘못 읽었고, 큰 스캔은 3400px라 메모리를 많이 썼음)
                    pg = doc.load_page(p_idx)
                    zoom = max(0.3, min(3.0, 2000 / max(pg.rect.width, pg.rect.height, 1)))
                    pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=80)
                    parts.append({"mime_type": "image/jpeg", "data": buf.getvalue()})
            doc.close()
            return parts, None
        except Exception as e:
            return [], f"{file_name}: PDF를 열 수 없습니다 ({e})."

    return [], f"{file_name}: 지원하지 않는 형식입니다."

def qa_batch_process_client_files(files, owner=None):
    """owner: 'MAIN APPLICANT' 또는 'FAMILY MEMBER' — 업로드 칸 기준으로 서류 주인을 표시."""
    def worker(f):
        label = f"{owner} | {f.name}" if owner else f.name
        return qa_prepare_document_for_gemini(f.getvalue(), f.type, label)
    with ThreadPoolExecutor(max_workers=2) as executor:  # [수정] 4→2: 동시에 펼치는 PDF 수를 줄여 순간 메모리 절반
        results = list(executor.map(worker, files))
    flat, warnings = [], []
    for parts, warn in results:
        flat.extend(parts)
        if warn:
            warnings.append(warn)
    return flat, warnings

# ==========================================
# 2. AI 질문지 분석 및 매핑
# ==========================================
QA_RULES = """
[CRITICAL RULES - MUST OBEY]
1. UNKNOWN INFO = OMIT: If the client documents do NOT explicitly answer Tuberculosis, Medical issues, Crime, Visa Refusals, or Biometrics, OMIT those fields entirely. NEVER guess "No".
2. ENGLISH TESTS: Only if the client explicitly has an IELTS, CELPIP, or Duolingo score, select the English-test YES option and fill in the scores. Otherwise leave it blank.
3. CANADA VISA HISTORY: If the client currently holds a Canadian permit (Visitor Record, Work Permit, Study Permit), record it in the Canada visa application history field (e.g., "Work Permit (Valid until YYYY-MM-DD)").
4. CURRENT JOB LOGIC: Today is {today}. A job whose end date is before this month is NOT current (is_current = false). Only a job the person still holds today is current.
5. TABLE ORDER: All history tables are most recent first, with no duplicates.
6. OVERSEAS RESIDENCE: If overseas residence is inferred only from overseas work, fill City/Country but leave From/To dates blank.
7. FAMILY INFO: Fill spouse and children information if available.
8. SIGNATURE / DATE OF SIGNING: Leave blank.
9. LANGUAGE: All values MUST be in English (Latin letters, numbers). Romanize Korean names exactly as they appear in the passport. NO KOREAN characters in values.
10. DATES: Use YYYY-MM-DD unless the field's nearby text shows another format (e.g., DD/MM/YYYY, or separate Year/Month boxes).
11. CONFLICTS: If documents disagree, prefer passport > permit/official letters > previous questionnaire > resume.
"""

PEOPLE_RULES = """
[WHO IS WHO - VERY IMPORTANT]
- Each client document header says whose document it is:
  * "[Document: MAIN APPLICANT | ...]" = a document of the MAIN APPLICANT (주 신청자).
  * "[Document: FAMILY MEMBER | ...]" = a document of a family member (spouse, common-law partner, or child).
- For each FAMILY MEMBER document, decide who that person is relative to the main applicant, using the documents themselves
  (marriage certificate, family relation certificate, birth date/age, previous questionnaire, names) and the questionnaire:
  * married spouse or common-law partner → SPOUSE sections (choose 기혼/married vs 사실혼/common-law from the evidence)
  * child → CHILD sections, oldest child = CHILD 1
- A FAMILY MEMBER document may be that person's OWN previous questionnaire. In it, the '신청자/Applicant' sections describe
  THAT FAMILY MEMBER (not our main applicant). Use it as that person's own data, and use its spouse/family sections to work out
  the relationship (e.g. if it lists our main applicant as its spouse → this person is the SPOUSE; if it lists our main applicant
  as a parent → this person is a CHILD).
- A MAIN APPLICANT document may still mention family members (e.g. spouse name in a previous questionnaire) — use that for the
  main applicant's spouse/family questions, but the main applicant's OWN data always comes from MAIN APPLICANT documents.
- Every field has a PERSON tag (MAIN APPLICANT / SPOUSE / CHILD n) and a SECTION tag. Fill each field ONLY with the data of that PERSON:
  * Sections titled '신청자 ...' / 'Applicant ...' (or unprefixed sections) = MAIN APPLICANT's own data.
  * Sections titled '배우자 ...' / 'Spouse ...' = SPOUSE's own data (spouse's address, education, work, travel, etc.).
  * Sections titled '자녀(1)' / '자녀(2)' / 'Child' = that child's data.
- Inside the MAIN APPLICANT's personal section, the questions "배우자 이름 / Spouse name / 배우자 생년월일" are about the SPOUSE.
  Inside the SPOUSE's personal section, the same questions are about the MAIN APPLICANT.
- '신청자 가족관계 정보' (applicant family table) = the MAIN APPLICANT's parents, spouse, children, siblings.
  '배우자 가족관계 정보' (spouse family table) = the SPOUSE's parents, siblings, and also the MAIN APPLICANT as 'Spouse' and their children.
- NEVER copy one person's data (address history, schools, jobs, travel, birth place, height, eye colour) into another person's section.
- FAMILY TABLES: list EVERY family member of that table's person — in this order: spouse/common-law partner, children (oldest first),
  father, mother, then siblings (oldest first). Fill every column you know for each person (full name, date of birth, country/city of birth,
  relationship, marital status, occupation, address). Take members from ALL documents: e.g. a child listed only in the spouse's
  questionnaire is still the main applicant's child, and the main applicant is the spouse's spouse.
- If there are NO family member documents, fill only the main applicant's sections (plus spouse/child names and dates if the main applicant's documents state them).
"""

def analyze_qa_for_fill(main_files, family_files, target_file):
    """반환: (result_dict | None, warnings, context)"""
    today = datetime.datetime.now(LOCAL_TZ).strftime("%B %d, %Y")
    people_rules = PEOPLE_RULES
    target_bytes = target_file.getvalue()
    is_docx = target_file.name.lower().endswith(".docx")

    source_parts, warnings = qa_batch_process_client_files(main_files or [], "MAIN APPLICANT")
    if family_files:
        fam_parts, fam_warn = qa_batch_process_client_files(family_files, "FAMILY MEMBER")
        source_parts += fam_parts
        warnings += fam_warn
    if not source_parts:
        st.error("읽을 수 있는 손님 자료가 없습니다.")
        return None, warnings, None

    if is_docx:
        form_text = qa_read_word_document_text(target_bytes, target_file.name)
        prompt = f"""
You are an expert Canadian immigration assistant filling out a blank questionnaire (Word document) using the client's existing documents.
{QA_RULES.format(today=today)}
{people_rules}
OUTPUT: Return ONLY a JSON object: {{"docx_fields": {{"<exact question/label text copied from the form>": "<answer>"}}}}
- Keys MUST be copied exactly (character for character) from the form text below, e.g. the Korean label "출생 도시" or "Date of Birth".
- Use the most specific label (e.g. "Father's Name", not just "Name").
- Only include fields you can answer from the client materials.

===== BLANK QUESTIONNAIRE (TARGET) =====
{form_text[:60000]}
===== END OF TARGET =====

===== CLIENT SOURCE MATERIALS =====
"""
        context = {"kind": "docx"}
    else:
        fields, has_xfa = extract_pdf_form_fields(target_bytes)
        if not fields:
            st.error("이 PDF에는 입력 가능한 칸(대화형 폼 필드)이 없습니다. 칸이 있는 PDF 또는 .docx 질문지를 올려주세요.")
            return None, warnings, None
        if has_xfa:
            warnings.append("이 PDF는 XFA(동적) 양식입니다. Adobe Acrobat에서는 채운 값이 보이지 않을 수 있으니 결과를 꼭 열어서 확인하세요.")
        tables = detect_tables(target_bytes, fields)
        page_text = ""
        try:
            d = fitz.open(stream=target_bytes, filetype="pdf")
            page_text = "\n".join(f"[Page {i + 1}]\n{p.get_text('text')}" for i, p in enumerate(d))
            d.close()
        except Exception:
            pass
        prompt = f"""
You are an expert Canadian immigration assistant filling out a blank fillable PDF questionnaire using the client's existing documents.
{QA_RULES.format(today=today)}
{people_rules}
HOW TO FILL:
- Each fillable field has a unique KEY listed below. Use KEYS EXACTLY as written (including any " [..]" suffix).
- TEXT / COMBOBOX: value is the answer text. For a COMBOBOX use one of its ALLOWED VALUES.
- CHECKBOX / RADIO: to select an option, set that option's KEY to "Yes". For a Yes/No question, select ONLY the one correct option key (e.g. "Q3 [Yes]": "Yes"). Never set "No" or "Off" — simply omit options that should not be selected.
- Use PAGE and NEARBY TEXT to understand which question each field belongs to.
- Decide what a box asks by its PRINTED LABEL first (the question printed right next to / above the box), then TOOLTIP, then NEARBY TEXT.
  KEY names are internal names that are often copied or wrong (e.g. a box named "Telephone" may actually be the bank-balance box) — never decide by the KEY name alone.
- Put a value only into a box whose label asks for exactly that kind of information. A phone number goes only into a phone/contact box, money only into a balance/amount box, etc.
- Current residential address and the most recent entry to Canada are intentionally NOT listed — the client fills them in. Do not try to fill them.
TABLES (work history, education, addresses, travel, relatives, etc.):
- Do NOT fill table cells by key. Instead return the table's records under "tables" -> table id, as a list of objects using the column ids ("c1", "c2", ...).
- List records MOST RECENT FIRST, each real record ONLY ONCE (never repeat the same job/school/address).
- Add "is_current": true for a record that was ongoing in the latest client document (e.g. "2020-04 ~ Present/Current" in a previous questionnaire). Leave its To column empty.
- Do NOT leave empty records to skip rows — the program places records into the right rows automatically
  (the pre-printed 'Current' row is always left blank for the client to update; all records start on the row below it).
- Fill each table with the data of that table's PERSON only.
PREVIOUS CURRENT ADDRESS (address-history / residence tables only):
- For every ADDRESS HISTORY table, also return under "current_address" -> that table id ONE record (same column ids) with the
  residential address that was the CURRENT address of that table's PERSON in their latest client document
  (e.g. 'Current residential address' / '현재 주소' / '현 거주지' in a previous questionnaire). Write the full address as written.
  From = the move-in date if a document states it; leave To empty. Omit the table if no current address is stated.
- Return it there even if it also appears in the history — the program compares and adds it to the history only when missing.
OUTPUT: Return ONLY a JSON object:
{{"pdf_fields": {{"<KEY>": "<value>"}},
  "tables": {{"<TABLE ID>": [{{"is_current": true, "c1": "2025-09", "c2": "Present", "c3": "..."}}, {{"is_current": false, "c1": "...", "c2": "..."}}]}},
  "current_address": {{"<ADDRESS TABLE ID>": {{"c1": "2023-05", "c3": "..."}}}}}}

===== TABLES OF THE TARGET FORM =====
{format_table_catalog(tables)}

===== OTHER FILLABLE FIELDS OF THE TARGET FORM =====
{format_field_catalog(fields)}
===== FORM PAGE TEXT (for context) =====
{page_text[:40000]}
===== END OF TARGET =====

===== CLIENT SOURCE MATERIALS =====
"""
        context = {"kind": "pdf", "fields": fields, "tables": tables}

    try:
        response = safe_generate_content([prompt] + source_parts, json_mode=True, thinking=THINKING_LEVEL)
        data = parse_json_response(response.text)
        if not isinstance(data, dict):
            raise ValueError("AI 응답 형식이 올바르지 않습니다.")
        return data, warnings, context
    except Exception as e:
        st.error(f"서류 분석 중 오류가 발생했습니다: {e}")
        return None, warnings, None

PHONE_RE = re.compile(r"^\+?\(?\d{1,4}\)?[\s.-]?\d{2,4}[\s.-]\d{3,4}[\s.-]?\d{3,4}$")
MONEY_LABEL_RE = re.compile(r"balance|amount|잔고|잔액|금액|salary|income|wage|급여|연봉|\$|cad|usd|krw", re.I)
PHONE_LABEL_RE = re.compile(r"phone|telephone|tel\b|mobile|cell|연락처|전화|휴대", re.I)
EMAIL_LABEL_RE = re.compile(r"e-?mail|이메일", re.I)
DATE_LABEL_RE = re.compile(r"yyyy|yy-mm|date|날짜|생년월일|from|to\b", re.I)

def check_value_fits_label(f, v):
    """값이 칸 라벨과 성격이 맞는지 간단 점검. 안 맞으면 경고 문구 반환 (해당 칸은 기본 '기입 안 함')."""
    if f["type"] != fitz.PDF_WIDGET_TYPE_TEXT:
        return ""
    label = " ".join(x for x in (f.get("printed_label"), f.get("label")) if x)
    if not label:
        return ""
    is_phone_val = bool(PHONE_RE.match(v.strip())) or bool(re.match(r"^(\+?82[\s-]?)?0?1[016789][\s-]?\d{3,4}[\s-]?\d{4}$", v.strip()))
    if MONEY_LABEL_RE.search(label) and not PHONE_LABEL_RE.search(label) and is_phone_val:
        return "⚠️ 금액 칸에 전화번호가 들어감 (기입 해제됨)"
    if EMAIL_LABEL_RE.search(label) and not PHONE_LABEL_RE.search(label) and "@" not in v:
        return "⚠️ 이메일 칸인데 이메일 형식이 아님 (기입 해제됨)"
    if "@" in v and not EMAIL_LABEL_RE.search(label):
        return "⚠️ 이메일 칸이 아닌데 이메일이 들어감 (기입 해제됨)"
    if PHONE_LABEL_RE.search(label) and not EMAIL_LABEL_RE.search(label) and not re.search(r"\d{3}", v) and not re.search(r"^(n/?a|none|없음)$", v, re.I):
        return "⚠️ 전화번호 칸인데 숫자가 없음 (기입 해제됨)"
    return ""

def build_review_rows(data, context):
    """AI 결과를 검토용 표로 변환 (없는 키·한글 값 표시)."""
    rows = []
    if context["kind"] == "pdf":
        by_key = {f["key"]: f for f in context["fields"] if not f["duplicate"]}
        ai_tables, _ = merge_previous_current_address(context.get("tables", []), data.get("tables"), data.get("current_address"))
        t_values, t_labels, t_warns = place_table_records(context.get("tables", []), ai_tables)
        context["table_warnings"] = t_warns
        plain = {k: v for k, v in (data.get("pdf_fields") or {}).items()
                 if not (by_key.get(k) or {}).get("table") and not (by_key.get(k) or {}).get("always_blank")}  # 표 칸은 표 로직 결과만 사용
        merged = list(t_values.items()) + list(plain.items())
        for k, v in merged:
            if v is None or str(v).strip() == "":
                continue
            f = by_key.get(k)
            if isinstance(v, bool):
                v = "Yes" if v else ""
                if not v:
                    continue
            v = str(v).strip()
            if f is not None and f["type"] in BUTTON_TYPES and v.lower() not in TRUE_WORDS:
                continue  # "No"/"Off" 지정은 체크하지 않으므로 표에서도 제외
            note = ""
            mismatch = check_value_fits_label(f, v) if f is not None else ""
            if f is None:
                note = "⚠️ 서식에 없는 칸 (기입 안 됨)"
            elif mismatch:
                note = mismatch
            elif HANGUL_RE.search(v):
                note = "⚠️ 한글 포함"
            elif f["choices"] and v.lower() not in [c.lower() for c in f["choices"]]:
                note = "⚠️ 선택지에 없는 값"
            rows.append({"기입": f is not None and not mismatch, "구역": ({"MAIN APPLICANT": "신청자", "SPOUSE": "배우자"}.get(f.get("person"), (f.get("person") or "").replace("CHILD", "자녀")) if f else ""),
                         "칸 (Key)": k,
                         "주변 문구": (t_labels.get(k) or (f.get("printed_label") if f else "") or (f["nearby"] if f else ""))[:80],
                         "값": v, "확인 필요": note})
    else:
        for k, v in (data.get("docx_fields") or {}).items():
            if v is None or str(v).strip() == "":
                continue
            v = str(v).strip()
            rows.append({"기입": True, "구역": "", "칸 (Key)": k, "주변 문구": "", "값": v,
                         "확인 필요": "⚠️ 한글 포함" if HANGUL_RE.search(v) else ""})
    return rows

# ==========================================
# 3. PDF 대화형 폼(Widget) 채우기 엔진
# ==========================================
TRUE_WORDS = {'yes', 'true', 'v', 'x', 'on', '1', 'checked', 'y'}

def _fit_fontsize(text, rect_width, base=10.0, min_size=6.0):
    size = base
    while size > min_size and fitz.get_text_length(text, fontname="cour", fontsize=size) > rect_width - 4:
        size -= 0.5
    return size

def _fit_multiline(text, width, height, max_size=9.0, min_size=5.0):
    """줄바꿈했을 때 칸 높이에 들어가는 가장 큰 글자 크기 (없으면 None)."""
    size = max_size
    words = text.split()
    while size >= min_size:
        lines, cur = 1, ""
        for wd in words:
            trial = (cur + " " + wd).strip()
            if fitz.get_text_length(trial, fontname="cour", fontsize=size) <= width - 4:
                cur = trial
            else:
                lines += 1
                cur = wd
        if lines * size * 1.3 + 3 <= height:
            return size
        size -= 0.5
    return None

def ensure_acroform_font(doc, alias="Cour", base_font="Courier"):
    """
    [수정] 질문지 PDF의 폼 글꼴 목록(DR)에 Courier가 없으면, Adobe가 칸을 다시 그릴 때 글자 크기를 무시하고
    크게 표시해서 'COMMUNITY MANAGE…'처럼 칸을 넘쳤음 → Courier를 폼 글꼴 목록에 등록.
    """
    try:
        cat = doc.pdf_catalog()
        af = doc.xref_get_key(cat, "AcroForm")
        if af[0] != "xref":
            return
        af_xref = int(af[1].split()[0])
        if doc.xref_get_key(af_xref, f"DR/Font/{alias}")[0] != "null":
            return
        fx = doc.get_new_xref()
        doc.update_object(fx, f"<< /Type /Font /Subtype /Type1 /BaseFont /{base_font} /Encoding /WinAnsiEncoding >>")
        if doc.xref_get_key(af_xref, "DR")[0] == "null":
            doc.xref_set_key(af_xref, "DR", "<< /Font << >> >>")
        elif doc.xref_get_key(af_xref, "DR/Font")[0] == "null":
            doc.xref_set_key(af_xref, "DR/Font", "<< >>")
        doc.xref_set_key(af_xref, f"DR/Font/{alias}", f"{fx} 0 R")
    except Exception:
        pass

def fill_qa_pdf_interactive(target_bytes, values_by_key, fields):
    """values_by_key: {key: value}. 필드 키 → xref로 정확히 해당 위젯만 채움."""
    doc = fitz.open(stream=target_bytes, filetype="pdf")
    ensure_acroform_font(doc)
    # 같은 이름 텍스트 필드(중복)도 함께 채우기 위해 이름 → 대표 키 매핑
    key_by_name = {f["name"]: f["key"] for f in fields if not f["duplicate"] and f["type"] not in BUTTON_TYPES}
    filled, skipped = 0, []

    for f in fields:
        key = key_by_name.get(f["name"], f["key"]) if f["duplicate"] else f["key"]
        if key not in values_by_key or f.get("always_blank"):
            continue
        val = str(values_by_key[key]).strip()
        if not val:
            continue
        page = doc[f["page"]]
        w = page.load_widget(f["xref"])
        if w is None:
            skipped.append(key)
            continue
        try:
            if f["type"] in BUTTON_TYPES:
                if val.lower() not in TRUE_WORDS:
                    continue  # "No"/"Off"는 아무것도 체크하지 않음
                w.field_value = f["on_state"] or True
                w.update()
            elif f["type"] in CHOICE_TYPES:
                match = next((c for c in f["choices"] if c.lower() == val.lower()), None)
                if match is None and not (w.field_flags & (1 << 18)):  # 편집 불가 콤보박스
                    skipped.append(key)
                    continue
                w.field_value = match or val
                w.update()
            else:
                w.field_flags &= ~1  # ReadOnly 해제
                if w.text_maxlen and len(val) > w.text_maxlen:
                    val = val[:w.text_maxlen]
                w.field_value = val
                w.text_font = "Cour"
                multiline = bool(w.field_flags & (1 << 12))
                if not multiline and not (w.field_flags & (1 << 24)):  # 콤(Comb) 칸 제외
                    base = w.text_fontsize if w.text_fontsize and w.text_fontsize > 0 else 10
                    size = _fit_fontsize(val, w.rect.width, base=min(base, 11))
                    too_long = fitz.get_text_length(val, fontname="cour", fontsize=size) > w.rect.width - 4
                    if too_long or size < 7.5:
                        # 한 줄로는 너무 작거나 안 들어가면 2~3줄로 줄바꿈 (예: 'Intermediate Environmental Designer')
                        ml = _fit_multiline(val, w.rect.width, w.rect.height)
                        if ml and (too_long or ml > size):
                            w.field_flags |= (1 << 12)
                            size = ml
                    w.text_fontsize = size
                w.update()
            filled += 1
        except Exception:
            skipped.append(key)

    doc.need_appearances(False)  # 우리가 만든 모양(글자 크기·줄바꿈) 그대로 표시
    out_buf = io.BytesIO()
    doc.save(out_buf, garbage=1, deflate=True)
    doc.close()
    return out_buf.getvalue(), filled, skipped

# ==========================================
# 4. Word(.docx) 질문지 채우기 엔진
# ==========================================
def _norm_label(s):
    return re.sub(r"[\s:：_\-\.\*]+", " ", (s or "")).strip().lower()

def fill_qa_docx(target_bytes, values_by_key):
    doc = docx.Document(io.BytesIO(target_bytes))
    BLUE_RGB = RGBColor(0x1F, 0x4E, 0x8C)
    # lxml 요소 자체를 set에 보관 (id()는 재사용될 수 있어 오작동)
    # [수정] 긴 라벨부터 매칭 → "Name"이 "Father's Name" 칸을 가로채지 않도록
    items = sorted(
        [(_norm_label(k), str(v).strip()) for k, v in values_by_key.items() if str(v).strip() and _norm_label(k)],
        key=lambda x: -len(x[0]),
    )
    used_labels, used_cells, used_paras = set(), set(), set()

    def insert_run(p, text):
        run = p.add_run(f" {text}")
        run.font.color.rgb = BLUE_RGB
        run.bold = True

    def iter_tables(container):
        for t in container.tables:
            yield t
            for row in t.rows:
                for cell in row.cells:
                    yield from iter_tables(cell)  # 중첩 표 지원

    for table in iter_tables(doc):
        for row in table.rows:
            # 병합 셀 중복 제거
            cells, seen = [], set()
            for c in row.cells:
                if c._tc not in seen:
                    seen.add(c._tc)
                    cells.append(c)
            for c_idx, cell in enumerate(cells):
                if cell._tc in used_cells:
                    continue
                c_norm = _norm_label(cell.text)
                if not c_norm:
                    continue
                for label, ans in items:
                    if label in used_labels:
                        continue
                    if c_norm == label or (label in c_norm and len(c_norm) <= len(label) + 25):
                        nxt = cells[c_idx + 1] if c_idx + 1 < len(cells) else None
                        if nxt is not None and not nxt.text.strip() and nxt._tc not in used_cells:
                            p = nxt.paragraphs[0] if nxt.paragraphs else nxt.add_paragraph()
                            insert_run(p, ans)
                            used_cells.add(nxt._tc)
                        elif "___" in cell.text or cell.text.strip().endswith((":", "：")):
                            p = cell.paragraphs[-1]
                            insert_run(p, ans)
                        else:
                            continue
                        used_cells.add(cell._tc)
                        used_labels.add(label)
                        break

    for p in doc.paragraphs:
        if p._p in used_paras:
            continue
        raw = p.text
        p_norm = _norm_label(raw)
        if not p_norm:
            continue
        for label, ans in items:
            if label in used_labels:
                continue
            if label in p_norm and ("___" in raw or raw.strip().endswith((":", "："))):
                insert_run(p, ans)
                used_paras.add(p._p)
                used_labels.add(label)
                break

    not_placed = [k for k, v in values_by_key.items()
                  if str(v).strip() and _norm_label(k) and _norm_label(k) not in used_labels]
    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue(), len(used_labels), not_placed

def build_output_file(rows, ctx, target_bytes, base_name):
    values = {r["칸 (Key)"]: r["값"] for r in rows if r.get("기입") and str(r.get("값", "")).strip()}
    if ctx["kind"] == "docx":
        out, filled, skipped = fill_qa_docx(target_bytes, values)
        return out, f"{base_name}_Info_Filled.docx", \
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document", filled, skipped
    out, filled, skipped = fill_qa_pdf_interactive(target_bytes, values, ctx["fields"])
    return out, f"{base_name}_Info_Filled.pdf", "application/pdf", filled, skipped

def files_signature(files):
    h = hashlib.md5()
    for f in files:
        if f is not None:
            h.update(f.name.encode())
            h.update(str(f.size).encode())
    return h.hexdigest()



# ==========================================
# 5-3. [메뉴 6] 서류 정보 일치 확인 엔진
# ==========================================
# 구조: AI는 서류마다 '적힌 그대로' 정보만 뽑고 → 비교·판단은 아래 규칙(코드)이 함.
# (날짜 비교를 AI에게 맡기면 놓치거나 틀릴 수 있어서)

XC_DOC_TYPES_KO = {
    "questionnaire": "질문지", "resume": "이력서", "employment_letter": "재직/경력증명서",
    "job_offer": "Job Offer", "work_permit": "워크퍼밋", "study_permit": "학생비자",
    "visitor_record": "Visitor Record", "passport": "여권", "lmia": "LMIA",
    "school_letter": "학교 서류", "submission_letter": "접수 확인서", "other": "기타 서류",
}

XC_PROMPT = """
You are a meticulous Canadian immigration case reviewer. Several documents of ONE client are attached
(each starts with a header like '--- [Document: FILE NAME] ---').
Your ONLY job is to EXTRACT facts exactly as written. Do NOT judge, fix, or compare anything.

Return ONLY this JSON:
{
 "documents": [
  {
   "file": "<exact FILE NAME from the header>",
   "doc_type": "questionnaire | resume | employment_letter | job_offer | work_permit | study_permit | visitor_record | passport | lmia | school_letter | submission_letter | other",
   "person_name": "<full name of the person this document is about, as written>",
   "dob": "YYYY-MM-DD or null",
   "passport_no": "<as written or null>",
   "doc_date": "<date this document was written / signed / issued, YYYY-MM-DD or YYYY-MM, or null>",
   "permit": null OR {
       "permit_type": "Work Permit | Study Permit | Visitor Record | ...",
       "is_closed": true if the permit names a specific employer (employer-specific / closed), false if 'open', null if unknown,
       "employer": "<employer name exactly as printed on the permit>",
       "occupation": "<occupation as printed>",
       "location": "<work location as printed>",
       "valid_from_raw": "<date text exactly as written>", "valid_from": "YYYY-MM-DD or null",
       "valid_to_raw": "<date text exactly as written>", "valid_to": "YYYY-MM-DD or null",
       "permit_no": "<as written>"
   },
   "permits_mentioned": [ {"permit_type": "", "employer": "", "valid_from_raw": "", "valid_from": "", "valid_to_raw": "", "valid_to": ""} ],
   "jobs": [
     {"employer": "<company name exactly as written in THIS document>",
      "job_title": "<as written>",
      "job_title_standard": "<standard English occupation name: expand abbreviations (ECE -> Early Childhood Educator, IT -> Infant Toddler), drop seniority words (Main/Lead/Senior/Head/Assistant) when it is the same occupation>",
      "location": "<city/address as written>",
      "country": "<country of the workplace if written or clearly implied by the city, else null>",
      "employment_type": "full-time | part-time | null (only if written or clearly stated)",
      "hours_per_week": <number of hours per week if written, else null>,
      "on_campus": true if the employer is the school the person was studying at (on-campus job), false if clearly off-campus, null if unknown,
      "start_raw": "<exactly as written>", "start": "YYYY-MM-DD or YYYY-MM or null",
      "end_raw": "<exactly as written>", "end": "YYYY-MM-DD or YYYY-MM or 'present' or null"}
   ],
   "studies": [
     {"school": "<school name as written>", "dli_no": "<DLI number if written, else null>",
      "program": "<program / field as written>", "level": "<certificate / diploma / bachelor / language course etc.>",
      "country": "<country of the school if written or clearly implied, else null>", "location": "<city as written>",
      "enrollment": "full-time | part-time | null",
      "program_length_months": <length of the program in months if written or clearly stated (e.g. '2-year diploma' = 24), else null>,
      "status": "completed | withdrawn | ongoing | null",
      "start_raw": "<exactly as written>", "start": "YYYY-MM-DD or YYYY-MM or null",
      "end_raw": "<exactly as written>", "end": "YYYY-MM-DD or YYYY-MM or 'present' or null"}
   ],
   "applications": [
     {"app_type": "Work Permit | PGWP | Study Permit | Visitor Record | ...",
      "received_raw": "<date the application was received / submitted, exactly as written>", "received": "YYYY-MM-DD or null"}
   ]
  }
 ],
 "companies": [
   {"names": ["<name 1 as written>", "<name 2 as written>"],
    "status": "confirmed | assumed",
    "evidence": "<short reason in Korean>"}
 ]
}

RULES:
1. Copy every *_raw value EXACTLY as written, even if it looks wrong (e.g. '2024.50.20'). In the normalized field put null if the
   written date is impossible (month > 12, day > 31). NEVER silently correct a date.
2. "jobs": list EVERY employment record of the main person found in the document (resume, questionnaire work-history table,
   employment letter, job offer). One entry per row/position. Ongoing job → end = "present".
   Do NOT include jobs of family members (spouse, parents) from a questionnaire.
3. "permit": only for an actual permit document (IMM 1442 etc.). For other documents that merely state permit details
   (e.g. a questionnaire saying 'current work permit valid until ...'), use "permits_mentioned".
   In "permits_mentioned" list EVERY past and current permit of the main person stated in the document
   (e.g. a status / visa history table in a questionnaire), each with its own dates.
3-1. "studies": every school / program of the main person (questionnaire education table, resume, LOA, enrolment or
   completion letter, transcript). Do NOT invent study dates from a study permit's validity dates.
   status: 'completed' if graduated / completed, 'withdrawn' if the person stopped or left the program, 'ongoing' if still studying.
3-2. "applications": permit applications whose RECEIVED / SUBMITTED date is written (IMM 5988 submission confirmation,
   acknowledgement of receipt, a questionnaire saying 'applied for PGWP on ...'). Do not list approved permits here.
3-3. "employment_type" / "hours_per_week": copy only what is written (e.g. 'Full-time', 'Part-time', '20 hrs/week',
   '주 40시간'). Never guess.
4. "companies": group the different spellings/names that refer to the SAME company across all documents
   (legal name vs operating/trade name, abbreviations, 'Ltd.' vs 'Limited').
   - status "confirmed" ONLY if a document itself shows the link (e.g. '12345 Ltd. dba CanNest', 'operating as',
     a letterhead/job offer/LMIA showing both names together). Put that proof in "evidence".
   - status "assumed" if there is no written proof but it is very likely the same employer (e.g. the permit employer and the
     resume employer for the same period/role). Explain in "evidence".
   - Include every company that appears, even alone (names with one entry).
5. Dates in the normalized fields must be ISO (YYYY-MM-DD, or YYYY-MM when only month is written).
"""

_XC_SUFFIX = re.compile(r"\b(ltd|limited|inc|incorporated|corp|corporation|co|company|llc|ltee|lt[eé]e|group|the)\b", re.I)

def xc_company_key(name):
    s = (name or "").lower().replace("&", " and ")
    s = re.sub(r"\b(dba|o/a|operating as|doing business as)\b.*$", "", s)
    s = re.sub(r"[^\w\s]", " ", s)
    s = _XC_SUFFIX.sub(" ", s)
    return re.sub(r"\s+", "", s)

_XC_MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}

def _xc_parse_text(t):
    """글자로 된 날짜 해석 → (y, m, d, prec) 또는 None. 불가능한 값이면 'invalid'."""
    t = (t or "").strip().lower()
    if not t:
        return None
    m = re.search(r"(\d{4})\s*[.\-/년]\s*(\d{1,2})(?:\s*[.\-/월]\s*(\d{1,2}))?", t)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        d = int(m.group(3)) if m.group(3) else None
        if not (1 <= mo <= 12) or (d is not None and not (1 <= d <= 31)):
            return "invalid"
        return (y, mo, d, "day" if d else "month")
    m = re.search(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*(\d{1,2})?(?:st|nd|rd|th)?,?\s*(\d{4})", t)
    if m:
        d = int(m.group(2)) if m.group(2) else None
        return (int(m.group(3)), _XC_MONTHS[m.group(1)], d, "day" if d else "month")
    m = re.search(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?,?\s*(\d{4})", t)
    if m:
        return (int(m.group(3)), _XC_MONTHS[m.group(2)], int(m.group(1)), "day")
    m = re.fullmatch(r"\D*((?:19|20)\d{2})\D*", t)  # 연도만 (예: '2014')
    if m:
        return (int(m.group(1)), 1, None, "year")
    return None

def xc_parse_date(norm, raw=""):
    """→ {'date': date|None, 'prec': 'day'|'month'|'year'|None, 'present': bool, 'invalid': bool, 'raw': str}"""
    out = {"date": None, "prec": None, "present": False, "invalid": False, "raw": (raw or norm or "") if (raw or norm) else ""}
    txt = (norm or "").strip().lower()
    raw_l = (raw or "").strip().lower()
    if txt in ("present", "current", "now", "ongoing") or re.search(r"present|current|now|현재|재직", raw_l):
        out["present"] = True
        return out
    # 서류에 적힌 그대로(raw)를 먼저 해석 — AI가 '2024.50.20'을 고쳐서 돌려줘도 원본 기준으로 잡음
    r = _xc_parse_text(raw) if raw else None
    if r is None:
        r = _xc_parse_text(norm)
    if r == "invalid":
        out["invalid"] = True
        return out
    if r is None:
        return out  # 날짜로 읽을 수 없음 (오류로 보지 않고 비교만 건너뜀)
    y, mo, d, prec = r
    try:
        out["date"] = datetime.date(y, mo, d or 1)
        out["prec"] = prec
    except ValueError:
        out["invalid"] = True  # 예: 2월 30일
    return out

def _xc_fmt(p):
    if p is None:
        return "-"
    if p["present"]:
        return "현재(재직중)"
    if p["invalid"]:
        return f"'{p['raw']}' (잘못된 날짜)"
    if p["date"] is None:
        return p["raw"] or "-"
    d = p["date"]
    if p["prec"] == "year":
        return str(d.year)
    if p["prec"] == "month":
        return f"{d.year}.{d.month:02d}"
    return f"{d.year}.{d.month:02d}.{d.day:02d}"

def _xc_cmp(a, b):
    """두 날짜 비교: -1 a<b, 0 같음, 1 a>b, None 비교불가, 'same_month' 정밀도가 낮아 판단 불가(같은 달/같은 해)"""
    if not a or not b or a["date"] is None or b["date"] is None:
        return None
    if a["prec"] == "day" and b["prec"] == "day":
        return (a["date"] > b["date"]) - (a["date"] < b["date"])
    if "year" in (a["prec"], b["prec"]):
        ka, kb = a["date"].year, b["date"].year
    else:
        ka, kb = (a["date"].year, a["date"].month), (b["date"].year, b["date"].month)
    if ka == kb:
        return "same_month"
    return (ka > kb) - (ka < kb)

_XC_WORD_STOP = {"and", "or", "of", "the", "en", "de", "du", "des", "et", "la", "le", "les", "in", "at", "for"}

def _xc_stem(t):
    # 복수형 정리 (providers → provider, educators → educator)
    if len(t) > 4 and t.endswith("ies"):
        return t[:-3] + "y"
    if len(t) > 3 and t.endswith("s") and not t.endswith("ss"):
        return t[:-1]
    return t

def _xc_tokens(s):
    return {_xc_stem(t) for t in re.findall(r"[a-z0-9가-힣]+", (s or "").lower()) if len(t) > 1 and t not in _XC_WORD_STOP}

def _xc_similar(a, b, th=0.5):
    """직책 등 비교. 영어/프랑스어 병기('A / B')는 각각 비교, 짧은 쪽 단어가 대부분 겹치면 같다고 봄."""
    pa = [x for x in re.split(r"\s+/\s+", a or "") if x.strip()] or [a or ""]
    pb = [x for x in re.split(r"\s+/\s+", b or "") if x.strip()] or [b or ""]
    for xa in pa:
        for xb in pb:
            ta, tb = _xc_tokens(xa), _xc_tokens(xb)
            if not ta or not tb:
                return True  # 한쪽이 비어 있으면 비교하지 않음
            if len(ta & tb) / min(len(ta), len(tb)) >= max(th, 0.6):
                return True
    return False

def _xc_same_place(a, b):
    ta, tb = _xc_tokens(a), _xc_tokens(b)
    if not ta or not tb:
        return True
    stop = {"bc", "canada", "on", "ab", "british", "columbia", "province", "street", "st", "ave", "road", "rd"}
    ta2, tb2 = ta - stop, tb - stop
    if not ta2 or not tb2:
        return True
    return bool(ta2 & tb2)

def _xc_ym(p, level="month"):
    """비교용 키: level='month' → (년, 월), 'year' → (년,)"""
    if not p or not p.get("date") or p.get("invalid"):
        return None
    if level == "year":
        return (p["date"].year,)
    if p.get("prec") == "year":
        return None
    return (p["date"].year, p["date"].month)

def _xc_key_str(k):
    return ".".join(f"{v:02d}" if i else str(v) for i, v in enumerate(k))

def xc_doc_date(d):
    """서류 작성일: AI가 읽은 값 → 없으면 파일명의 날짜 (예: QA_WP_2025.12.pdf)"""
    p = xc_parse_date(d.get("doc_date"), d.get("doc_date"))
    if p["date"]:
        return p
    m = re.search(r"(20\d{2})[._\-](\d{1,2})(?:[._\-](\d{1,2}))?", d.get("file") or "")
    if m:
        norm = f"{m.group(1)}-{int(m.group(2)):02d}" + (f"-{int(m.group(3)):02d}" if m.group(3) else "")
        p = xc_parse_date(norm, norm)
        if p["date"]:
            return p
    return None

_XC_PLACE_STOP = {"bc", "canada", "on", "ab", "qc", "mb", "sk", "ns", "nb", "british", "columbia", "ontario", "alberta",
                  "province", "street", "st", "ave", "avenue", "road", "rd", "drive", "dr", "blvd", "unit", "suite",
                  "korea", "republic", "of", "south", "usa", "city"}

def _xc_city_tokens(loc):
    """주소에서 도시 이름 후보만 (번지·우편번호·도로명·주/나라 제거)"""
    s = re.sub(r"\b[a-z]\d[a-z]\s?\d[a-z]\d\b", " ", (loc or "").lower())  # 캐나다 우편번호
    toks = {t for t in re.findall(r"[a-z가-힣]+", s) if len(t) > 2 and t not in _XC_PLACE_STOP}
    return toks

# ------------------------------------------
# 5-3b. [메뉴 6] 날짜별 신분 규정 — 공지 내용(날짜·시간)이 바뀌면 이 표만 고치면 됨
# ------------------------------------------
_D = datetime.date
_ONE = datetime.timedelta(days=1)
XC_FAR_PAST, XC_FAR_FUTURE = _D(1900, 1, 1), _D(2100, 12, 31)

# SP 소지자 Off-campus 근무 (학기 중): (시작, 끝, 주당 한도 — None이면 시간 제한 없음, 이름, 확인할 조건)
XC_SP_WORK_RULES = [
    (XC_FAR_PAST, _D(2022, 11, 14), 20, "학기 중 주 20시간 (기존 기준)", None),
    (_D(2022, 11, 15), _D(2023, 12, 31), None, "Public Policy 적용기간 (1차)",
     "2022.10.07 이전 SP 접수 · DLI 풀타임 재학 · 2023.12.31까지 캐나다 거주 또는 입국"),
    (_D(2024, 1, 1), _D(2024, 4, 30), None, "Public Policy 적용기간 (2차 연장)",
     "2023.12.07 이전 SP 접수 · DLI 풀타임 재학 · 2024.04.30까지 캐나다 거주 또는 입국"),
    (_D(2024, 5, 1), _D(2024, 11, 7), 20, "학기 중 주 20시간", None),
    (_D(2024, 11, 8), XC_FAR_FUTURE, 24, "학기 중 주 24시간", None),
]
# WP 소지자 SP 없이 학업 (Public Policy, 현재 만료): (시작, 끝, 확인할 조건)
XC_WP_STUDY_PP = (_D(2023, 6, 27), _D(2026, 6, 27),
                  "WP 신규 또는 연장 신청이 2023.06.07 이전에 접수됐는지 (Maintained status 포함)")
XC_WP_STUDY_SHORT_MONTHS = 6        # 그 외 기간: 6개월 이하 과정만 SP 없이 가능
XC_DLI_NEW_SP_FROM = _D(2024, 11, 8)  # 이날 이후 다른 DLI로 옮기면 새 SP 필요
XC_PROGRAM_GAP_DAYS = 150            # 학업 종료 후 150일 이내 새 프로그램 → 그 사이 풀타임 가능
XC_WITHDRAW_DAYS = 90                # 학업 중단 후 90일 이내 다른 퍼밋 신청, 지나면 Restoration
XC_POSTGRAD_MIN_MONTHS = 8           # 졸업 후 WP 대기 중 근무: 8개월 이상 풀타임 과정

# 화면에 보여줄 기준표 (위 숫자와 같은 내용)
XC_RULES_GUIDE = [
    {"구분": "SP Off-campus 근무", "기간": "~ 2022.11.14", "기준": "학기 중 주 20시간 (공지 이전 기존 기준)"},
    {"구분": "SP Off-campus 근무", "기간": "2022.11.15 ~ 2023.12.31",
     "기준": "풀타임 가능 (Public Policy 1차) — 2022.10.07 이전 SP 접수 + DLI 풀타임 + 2023.12.31까지 캐나다 거주/입국"},
    {"구분": "SP Off-campus 근무", "기간": "2024.01.01 ~ 2024.04.30",
     "기준": "풀타임 가능 (2차 연장) — 2023.12.07 이전 SP 접수 + DLI 풀타임 + 2024.04.30까지 캐나다 거주/입국"},
    {"구분": "SP Off-campus 근무", "기간": "2024.05.01 ~ 2024.11.07", "기준": "학기 중 최대 주 20시간"},
    {"구분": "SP Off-campus 근무", "기간": "2024.11.08 ~ 현재", "기준": "학기 중 최대 주 24시간"},
    {"구분": "WP 소지자 학업", "기간": "2023.06.27 ~ 2026.06.27 (만료)",
     "기준": "과정 길이 무관 SP 없이 학업 — 2023.06.07 이전 WP 신규/연장 접수자 (Maintained 포함)"},
    {"구분": "WP 소지자 학업", "기간": "그 외 (2026.09.04 ~ 현재)", "기준": "6개월 이하 과정만 SP 없이 가능, 6개월 초과는 SP 필수"},
    {"구분": "학교(DLI) 변경", "기간": "2024.11.08 ~ 현재", "기준": "다른 DLI로 옮기면 새 SP 필수 (이전엔 IRCC 계정에서 DLI 번호만 변경)"},
    {"구분": "SP 신분 유지", "기간": "-", "기준": "SP 만료일이 남아 있어도 Completion date 기준 신분 만료"},
    {"구분": "프로그램 변경·중단", "기간": "-",
     "기준": "학업 종료 후 150일 이내 새 프로그램 시작 → 그 전까지 풀타임 가능 · 중단 → 90일 이내 다른 퍼밋 신청, 지나면 Restoration"},
    {"구분": "졸업 후 WP 대기 중 근무", "기간": "-",
     "기준": "① 신청 시점 유효한 SP ② 프로그램 완료 ③ DLI 8개월 이상 풀타임 과정 ④ 재학 중 Off-campus 규정 준수 → 모두 충족 시 결과 전까지 풀타임"},
]

def _xc_num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"\d+(?:\.\d+)?", str(v))
    return float(m.group()) if m else None

def _xc_month_end(d):
    nxt = _D(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return nxt - _ONE

def _xc_start_date(p):
    if not p or p.get("invalid") or not p.get("date"):
        return None
    return p["date"]

def _xc_end_date(p, default=None):
    """종료일 → 날짜. 월만 적혔으면 그 달 말일, 연도만이면 12월 31일, 재직중/재학중이면 default"""
    if not p:
        return None
    if p.get("present"):
        return default
    if p.get("invalid") or not p.get("date"):
        return None
    d = p["date"]
    if p.get("prec") == "year":
        return _D(d.year, 12, 31)
    if p.get("prec") == "month":
        return _xc_month_end(d)
    return d

def _iv_norm(ivs):
    out = []
    for a, b in sorted(x for x in ivs if x and x[0] <= x[1]):
        if out and a <= out[-1][1] + _ONE:
            out[-1] = (out[-1][0], max(out[-1][1], b))
        else:
            out.append((a, b))
    return out

def _iv_and(A, B):
    out = []
    for a1, b1 in _iv_norm(A):
        for a2, b2 in _iv_norm(B):
            a, b = max(a1, a2), min(b1, b2)
            if a <= b:
                out.append((a, b))
    return _iv_norm(out)

def _iv_sub(A, B):
    res = _iv_norm(A)
    for a2, b2 in _iv_norm(B):
        nxt = []
        for a1, b1 in res:
            if b2 < a1 or a2 > b1:
                nxt.append((a1, b1))
                continue
            if a1 < a2:
                nxt.append((a1, a2 - _ONE))
            if b2 < b1:
                nxt.append((b2 + _ONE, b1))
        res = nxt
    return res

def _iv_days(A):
    return sum((b - a).days + 1 for a, b in _iv_norm(A))

def _xc_d(d):
    return f"{d.year}.{d.month:02d}.{d.day:02d}"

def _xc_iv(iv, today):
    a, b = iv
    return f"{_xc_d(a)} ~ " + ("현재" if b >= today else _xc_d(b))

def xc_permit_class(t):
    """퍼밋 종류 → 'study' | 'work' | 'coop' | 'visitor' | None"""
    t = (t or "").lower()
    if re.search(r"co-?op", t):
        return "coop"
    if re.search(r"study|student|\bsp\b|학생|학업|스터디", t):
        return "study"
    if re.search(r"work|pgwp|\bowp\b|bowp|lmia|\biec\b|working\s*holiday|\bwp\b|워크|취업|워홀", t):
        return "work"
    if re.search(r"visitor|\bvr\b|\btrv\b|방문", t):
        return "visitor"
    return None

_XC_CA_RE = re.compile(r"canada|캐나다|british\s*columbia|\bb\.?c\.?\b|ontario|alberta|manitoba|saskatchewan|quebec|"
                       r"nova\s*scotia|new\s*brunswick|newfoundland|yukon|vancouver|burnaby|surrey|richmond|coquitlam|"
                       r"langley|toronto|mississauga|calgary|edmonton|victoria|kelowna|nanaimo|winnipeg|ottawa|montreal|"
                       r"halifax|regina|saskatoon|\b[a-z]\d[a-z]\s?\d[a-z]\d\b", re.I)
_XC_NONCA_RE = re.compile(r"korea|대한민국|한국|서울|seoul|busan|부산|incheon|인천|경기|대구|대전|광주|울산|japan|일본|"
                          r"china|중국|philippines|vietnam|united\s*states|\busa\b", re.I)

def xc_in_canada(country, location):
    """True / False / None(모름)"""
    c = (country or "").strip()
    if c:
        return bool(re.search(r"canada|캐나다", c, re.I))
    loc = location or ""
    if _XC_CA_RE.search(loc):
        return True
    if _XC_NONCA_RE.search(loc):
        return False
    return None

def xc_status_timeline(docs, permits, today):
    """
    퍼밋(실물 + 다른 서류에 적힌 것) + 신청 기록 → 체류 신분 기간.
    반환: (기간 목록, 신청 목록, 졸업 후 WP 대기 기간 목록)
    """
    def short(d):
        return XC_DOC_TYPES_KO.get(d.get("doc_type"), "서류")
    ents = []

    def add(cls, vf, vt, src, ptype):
        a, b = _xc_start_date(vf), _xc_end_date(vt)
        if cls is None or a is None or b is None or b < a:
            return
        for e in ents:  # 같은 퍼밋이 여러 서류에 적힌 경우 하나로 (한 달 이내 차이)
            if e["cls"] == cls and abs((e["from"] - a).days) <= 31 and abs((e["to"] - b).days) <= 31:
                if src not in e["src"]:
                    e["src"].append(src)
                return
        ents.append({"cls": cls, "from": a, "to": b, "src": [src], "type": ptype or "", "maintained": False})

    for pm in permits:  # 실물 퍼밋 먼저 (날짜가 가장 정확)
        add(xc_permit_class(pm["p"].get("permit_type")), pm["vf"], pm["vt"], short(pm["doc"]), pm["p"].get("permit_type"))
    for d in docs:
        for m in d.get("permits_mentioned") or []:
            add(xc_permit_class(m.get("permit_type")), xc_parse_date(m.get("valid_from"), m.get("valid_from_raw")),
                xc_parse_date(m.get("valid_to"), m.get("valid_to_raw")), short(d), m.get("permit_type"))

    apps = []
    for d in docs:
        for a in d.get("applications") or []:
            dt = _xc_start_date(xc_parse_date(a.get("received"), a.get("received_raw")))
            cls = xc_permit_class(a.get("app_type"))
            if dt and cls and not any(x["cls"] == cls and abs((x["date"] - dt).days) <= 3 for x in apps):
                apps.append({"cls": cls, "date": dt, "type": a.get("app_type") or "", "src": short(d)})
    apps.sort(key=lambda x: x["date"])

    base = list(ents)
    postgrad = []
    for ap in apps:
        holding = [e for e in base if e["from"] <= ap["date"] <= e["to"]]
        same = [e for e in holding if e["cls"] == ap["cls"]]
        later = [e["from"] for e in base if e["cls"] == ap["cls"] and e["from"] > ap["date"]]
        stop = (min(later) - _ONE) if later else today
        if same:  # 같은 종류 연장 신청 → 결과 전까지 Maintained status
            end_cur = max(e["to"] for e in same)
            if stop > end_cur:
                ents.append({"cls": ap["cls"], "from": end_cur + _ONE, "to": stop, "src": [ap["src"]],
                             "type": f"{ap['type']} (Maintained status)", "maintained": True})
        elif ap["cls"] == "work":
            sps = [e for e in holding if e["cls"] == "study"]
            if sps:  # SP 유효할 때 WP(PGWP 등) 신청 → 졸업 후 대기 기간
                postgrad.append({"from": ap["date"], "to": max(stop, ap["date"]), "app": ap,
                                 "sp": max(sps, key=lambda e: e["to"])})
    return ents, apps, postgrad

def xc_collect_studies(docs, today):
    """서류마다 적힌 학업 기록 → 학교·시작일 기준으로 합침"""
    out = []
    for d in docs:
        src = XC_DOC_TYPES_KO.get(d.get("doc_type"), "서류")
        for s in d.get("studies") or []:
            sp = xc_parse_date(s.get("start"), s.get("start_raw"))
            ep = xc_parse_date(s.get("end"), s.get("end_raw"))
            status = (s.get("status") or "").lower().strip()
            if ep.get("present"):
                status = status or "ongoing"
            a = _xc_start_date(sp)
            if a is None:
                continue
            b = _xc_end_date(ep, today)
            if b is None and status == "ongoing":
                b = today
            months = _xc_num(s.get("program_length_months"))
            rec = {"school": s.get("school") or "?", "program": s.get("program") or "", "key": xc_company_key(s.get("school")),
                   "dli": re.sub(r"\W", "", (s.get("dli_no") or "").upper()), "from": a, "to": b, "status": status,
                   "enroll": (s.get("enrollment") or "").lower(), "months": months,
                   "canada": xc_in_canada(s.get("country"), " ".join(x for x in (s.get("location"), s.get("school")) if x)),
                   "src": [src]}
            dup = next((x for x in out if x["key"] and x["key"] == rec["key"] and abs((x["from"] - a).days) <= 45), None)
            if dup:
                for k in ("to", "status", "enroll", "months", "dli", "program"):
                    if not dup[k] and rec[k]:
                        dup[k] = rec[k]
                if dup["canada"] is None:
                    dup["canada"] = rec["canada"]
                if src not in dup["src"]:
                    dup["src"].append(src)
                continue
            out.append(rec)
    for s in out:
        if s["months"] is None and s["to"] and s["status"] == "completed":
            s["months_est"] = round(((s["to"] - s["from"]).days + 1) / 30.44)
    return sorted(out, key=lambda x: x["from"])

def _xc_level(rows):
    txt = " ".join(str(c) for r in rows for c in r)
    if "❌" in txt:
        return "red"
    if "🟦" in txt or "⚠️" in txt:
        return "yellow"
    return None

def xc_status_checks(docs, clusters, permits, today):
    """
    날짜별 신분 규정 확인.
    - 학생비자(SP)만 있던 기간의 캐나다 근무: Public Policy 기간이면 '🟦 Public Policy 적용기간', 아니면 주당 시간 한도로 판단
    - WP 소지자 SP 없이 학업 · 학교(DLI) 변경 시 새 SP · 완료/중단 후 신분 · 졸업 후 WP 대기 중 근무
    반환: (groups, oks)
    """
    groups, oks = [], []
    ents, apps, postgrad = xc_status_timeline(docs, permits, today)
    studies_all = xc_collect_studies(docs, today)
    studies = [s for s in studies_all if s["canada"] is not False]
    W = [(e["from"], e["to"]) for e in ents if e["cls"] == "work"]
    S = [(e["from"], e["to"]) for e in ents if e["cls"] == "study"]
    C = [(e["from"], e["to"]) for e in ents if e["cls"] == "coop"]
    PG = [(p["from"], p["to"]) for p in postgrad]
    dated_studies = [s for s in studies if s["to"]]
    study_iv = _iv_norm([(s["from"], s["to"]) for s in dated_studies])

    def study_ending(d):
        c = [s for s in dated_studies if s["to"] == d]
        return c[0] if c else None

    # ===== A. 학생비자(SP) 기간 중 근무 =====
    rows, checks, notes, kinds = [], [], [], []
    pp_used, over_hours, unknown_hours, pg_rows, unknown_country = [], False, False, False, False
    job_rows = []  # (회사 순서, 시작일, 행) → 회사별 날짜순으로 정렬
    for c in clusters:
        its = c["items"]
        flags = [xc_in_canada(x.get("country"), x["location"]) for x in its]
        if flags and all(f is False for f in flags):
            continue  # 해외 근무
        spans = []
        for x in its:
            dd = x["docdate"]["date"] if x.get("docdate") and x["docdate"].get("date") else None
            dflt = min(today, _xc_month_end(dd)) if dd else today  # '재직중'은 그 서류 작성 시점까지
            a, b = _xc_start_date(x["s"]), _xc_end_date(x["e"], dflt)
            if a and b and a <= b:
                spans.append((a, b))
        if not spans:
            continue
        job = (min(a for a, _ in spans), max(b for _, b in spans))
        comp = next((x["employer"] for x in its if x["employer"]), "?")
        hours_l = [x["hours"] for x in its if x.get("hours") is not None]
        hours = max(hours_l) if hours_l else None
        ftype = "full" if any("full" in x.get("ftype", "") or "풀" in x.get("ftype", "") for x in its) else \
                ("part" if any("part" in x.get("ftype", "") or "파트" in x.get("ftype", "") for x in its) else None)
        desc = {"full": "풀타임", "part": "파트타임"}.get(ftype, "형태 미확인") + (f" · 주 {hours:g}시간" if hours is not None else "")
        order = len(job_rows)

        def put(iv, basis, verdict, _c=comp, _d=desc, _o=order):
            job_rows.append((_o, iv[0], [_c, _xc_iv(iv, today), _d, basis, verdict]))

        cov = _iv_sub(_iv_and([job], S + PG + C), W)  # WP(Maintained 포함)가 있던 기간은 제외
        if not cov:
            continue
        if not any(f is True for f in flags):
            unknown_country = True
        if any(x.get("on_campus") for x in its):
            for iv in cov:
                put(iv, "교내(On-campus) 근무", "✅ 시간 제한 없음")
            continue

        def over(lim):
            return (hours > lim) if hours is not None else (ftype == "full")

        pg_part = _iv_and(cov, PG)
        rest = _iv_sub(cov, PG)
        for iv in pg_part:
            put(iv, "졸업 후 WP 결과 대기", "🟦 아래 요건 4가지 충족 시 풀타임 가능")
            pg_rows = True
        for iv in _iv_and(rest, C):
            put(iv, "Co-op 퍼밋", "⚠️ 과정에 포함된 실습(Co-op) 근무인지 확인")
        rest = _iv_sub(rest, C)

        if study_iv:
            in_study = _iv_and(rest, study_iv)
            for iv in _iv_and(rest, [(XC_FAR_PAST, study_iv[0][0] - _ONE)]):
                put(iv, "학업 시작 전",
                             "❌ 확인 필요 — 프로그램 시작 전에는 Off-campus 근무 불가")
                kinds.append("학업 시작 전 근무")
            for (a1, b1), (a2, b2) in zip(study_iv, study_iv[1:]):
                gap = (a2 - b1).days - 1
                prev = study_ending(b1)
                for iv in _iv_and(rest, [(b1 + _ONE, a2 - _ONE)]):
                    if prev and prev["status"] == "withdrawn":
                        put(iv, "학업 중단 후",
                                     f"❌ 확인 필요 — 중단 후 {XC_WITHDRAW_DAYS}일 이내 다른 퍼밋 신청 / Restoration 여부")
                        kinds.append("학업 중단 후 근무")
                    elif gap <= XC_PROGRAM_GAP_DAYS:
                        put(iv, f"프로그램 사이 공백 {gap}일",
                                     f"✅ {XC_PROGRAM_GAP_DAYS}일 이내 다음 프로그램 시작 — 풀타임 가능")
                    else:
                        put(iv, f"프로그램 사이 공백 {gap}일",
                                     f"❌ 확인 필요 — {XC_PROGRAM_GAP_DAYS}일 초과 공백 중 근무")
                        kinds.append("프로그램 사이 150일 초과")
            last_end = study_iv[-1][1]
            prev = study_ending(last_end)
            for iv in _iv_and(rest, [(last_end + _ONE, XC_FAR_FUTURE)]):
                if prev and prev["status"] == "withdrawn":
                    put(iv, "학업 중단 후",
                                 f"❌ 확인 필요 — 중단 후 {XC_WITHDRAW_DAYS}일 이내 다른 퍼밋 신청 / Restoration 여부")
                    kinds.append("학업 중단 후 근무")
                else:
                    put(iv, f"학업 완료({_xc_d(last_end)}) 후",
                                 "❌ 확인 필요 — Completion date 기준 신분 만료 (WP 신청 기록 없음)")
                    kinds.append("학업 완료 후 근무")
        else:
            in_study = rest

        for ra, rb, lim, name, cond in XC_SP_WORK_RULES:
            for iv in _iv_and(in_study, [(ra, rb)]):
                if lim is None:
                    if hours is not None and hours <= 20:
                        verdict = "✅ 기준 충족"
                    else:
                        verdict = "🟦 Public Policy 적용기간" + ("" if ftype == "full" or hours is not None else " (풀타임이었다면 적용)")
                        if name not in pp_used:
                            pp_used.append(name)
                else:
                    if over(lim):
                        verdict = f"❌ 확인 필요 — 학기 중 주 {lim}시간 초과"
                        over_hours = True
                    elif hours is None:
                        verdict = f"⚠️ 주당 근무시간 확인 (학기 중 {lim}시간 이하인지)"
                        unknown_hours = True
                    else:
                        verdict = "✅ 기준 충족"
                put(iv, name, verdict)

    rows = [r for _, _, r in sorted(job_rows, key=lambda t: (t[0], t[1]))]
    if rows:
        lv = _xc_level(rows)
        for name in pp_used:
            cond = next(r[4] for r in XC_SP_WORK_RULES if r[3] == name)
            checks.append(f"{name} 요건 확인 — {cond}")
        if over_hours:
            kinds.insert(0, "주당 시간 초과 의심")
            checks.append("초과로 표시된 구간이 정규 방학(Scheduled break) 기간이었는지, 실제 주당 근무시간 확인 (LOE·페이스텁·T4)")
        if unknown_hours:
            checks.append("주당 근무시간이 서류에 없음 — LOE·페이스텁으로 학기 중 한도 이하였는지 확인")
        if pp_used:
            kinds.append("Public Policy 적용기간")
        if pg_rows:
            kinds.append("졸업 후 WP 대기 중 근무")
            for p in postgrad:
                ap, sp = p["app"], p["sp"]
                done = [s for s in dated_studies if s["status"] == "completed" and s["to"] <= ap["date"]]
                last = max(done, key=lambda s: s["to"]) if done else None
                m = (last.get("months") or last.get("months_est")) if last else None
                c1 = f"✅ SP 만료 {_xc_d(sp['to'])}" if ap["date"] <= sp["to"] else "❌ 신청 시 SP 만료"
                c2 = f"✅ {_xc_d(last['to'])} 완료" if last else "⚠️ 완료일 확인"
                if m is None:
                    c3 = "⚠️ 과정 길이·풀타임 여부 확인"
                else:
                    c3 = (f"✅ {m:g}개월" if m >= XC_POSTGRAD_MIN_MONTHS else f"❌ {m:g}개월 ({XC_POSTGRAD_MIN_MONTHS}개월 미만)") + \
                         ("" if "full" in (last.get("enroll") or "") else " · 풀타임 여부 확인")
                c4 = "⚠️ 재학 중 근무시간 초과 의심 구간 있음" if over_hours else "✅ 확인된 범위에서 문제 없음"
                checks.append(f"졸업 후 근무 요건 ({ap['type'] or 'WP'} {_xc_d(ap['date'])} 신청): ① 신청 시점 유효한 SP {c1} · "
                              f"② 프로그램 완료 {c2} · ③ DLI {XC_POSTGRAD_MIN_MONTHS}개월 이상 풀타임 과정 {c3} · ④ 재학 중 Off-campus 규정 준수 {c4}")
        if "학업 완료 후 근무" in kinds:
            checks.append("학업 완료 후 근무 — WP(PGWP 등) 신청 접수일 확인 (Submission Confirmation Letter), 신청 전 근무였다면 무단 근무 가능성")
        if "학업 시작 전 근무" in kinds:
            checks.append("프로그램 시작일 확인 — Off-campus 근무는 학업 시작 후부터 가능")
        notes.append("SP만 있고 WP(Maintained 포함)가 없던 기간의 캐나다 근무만 비교했습니다. 판정은 '학기 중' 기준이며 정규 방학 중에는 풀타임 가능합니다.")
        if not study_iv:
            notes.append("🟡 학업 기간 정보가 없어 SP 기간 전체를 재학 중으로 보고 판단했습니다. 재학·졸업 날짜를 확인해 주세요.")
        if unknown_country:
            notes.append("🟡 근무 국가가 적혀 있지 않은 근무도 캐나다 근무로 보고 비교했습니다.")
        if lv:
            ku = list(dict.fromkeys(kinds))
            groups.append({"level": lv, "title": "학생비자(SP) 기간 중 근무" + (f": {', '.join(ku)}" if ku else ": 근무시간 확인"),
                           "columns": ["회사", "근무 구간", "근무 형태", "적용 기준", "판정"], "rows": rows,
                           "checks": list(dict.fromkeys(checks)), "notes": notes})
        else:
            oks.append("SP 기간 근무시간")

    # ===== B. WP 소지자 SP 없이 학업 =====
    if ents:
        pa, pb, pcond = XC_WP_STUDY_PP
        rows, checks, kinds, pp_hit, beyond, unknown_len = [], [], [], False, False, False
        for s in dated_studies:
            iv = (s["from"], s["to"])
            unc = _iv_sub([iv], S)
            if _iv_days(unc) <= 31:
                continue  # SP로 덮임 (한 달 이내 차이는 무시)
            months = s.get("months") or s.get("months_est")
            short_prog = months is not None and months <= XC_WP_STUDY_SHORT_MONTHS
            name = s["school"] + (f" · {s['program']}" if s["program"] else "") + (f" ({months:g}개월)" if months else "")
            period = _xc_iv(iv, today)
            pieces, study_pp = [], False
            for piece in _iv_and(unc, W):
                for a, b, kind in ((XC_FAR_PAST, pa - _ONE, "gen"), (pa, pb, "pp"), (pb + _ONE, XC_FAR_FUTURE, "gen")):
                    for x in _iv_and([piece], [(a, b)]):
                        if short_prog:
                            verdict = f"✅ {XC_WP_STUDY_SHORT_MONTHS}개월 이하 과정 — SP 불필요"
                        elif kind == "pp":
                            verdict = "🟦 Public Policy 적용기간 (WP 소지자 SP 없이 학업)"
                            pp_hit = study_pp = True
                        else:
                            verdict = f"❌ 확인 필요 — {XC_WP_STUDY_SHORT_MONTHS}개월 초과 과정은 SP 필요" + \
                                      (" (과정 길이 미확인)" if months is None else "")
                            unknown_len = unknown_len or months is None
                            if study_pp and x[0] > pb:
                                beyond = True
                            kinds.append("SP 없이 학업")
                        if pieces and pieces[-1][2] == verdict and pieces[-1][1] + _ONE >= x[0]:
                            pieces[-1] = (pieces[-1][0], x[1], verdict)
                        else:
                            pieces.append((x[0], x[1], verdict))
            for x0, x1, verdict in pieces:
                rows.append([name, period, _xc_iv((x0, x1), today), "워크퍼밋", verdict])
            for piece in _iv_sub(unc, W):
                rows.append([name, period, _xc_iv(piece, today), "확인된 퍼밋 없음", "⚠️ 학업 기간 체류 신분 확인"])
                kinds.append("학업 기간 퍼밋 미확인")
        if rows:
            if pp_hit:
                kinds.insert(0, "Public Policy 적용기간")
                checks.append(f"Public Policy 요건 확인 — {pcond}")
            if beyond:
                checks.append(f"{_xc_d(pb)} 이후 계속 수강한 부분은 SP 필요 여부 확인")
            if unknown_len:
                checks.append(f"과정 길이({XC_WP_STUDY_SHORT_MONTHS}개월 이하인지) 확인 — LOA·재학증명서")
            if any("퍼밋 없음" in r[3] for r in rows):
                checks.append("학업 기간에 해당하는 퍼밋 서류가 빠졌는지 확인")
            lv = _xc_level(rows)
            if lv:
                groups.append({"level": lv, "title": "SP 없이 학업한 기간: " + ", ".join(dict.fromkeys(kinds or ["확인 필요"])),
                               "columns": ["학교·과정", "학업 기간", "해당 구간", "보유 퍼밋", "판정"], "rows": rows,
                               "checks": checks, "notes": ["캐나다 학업 중 SP로 덮이지 않은 기간만 표시했습니다."]})
            else:
                oks.append("WP 소지자 학업 기준")

    # ===== C. 학교(DLI) 변경 시 새 SP =====
    rows = []
    for prev, nxt in zip(studies, studies[1:]):
        if prev["dli"] and nxt["dli"]:
            if prev["dli"] == nxt["dli"]:
                continue
        elif prev["key"] == nxt["key"]:
            continue
        if not _iv_and([(nxt["from"], nxt["from"])], S):
            continue  # 새 학교 시작 때 SP 소지자가 아님
        if nxt["from"] >= XC_DLI_NEW_SP_FROM:
            new_sp = [e for e in ents if e["cls"] == "study" and not e["maintained"]
                      and prev["from"] + datetime.timedelta(days=30) < e["from"] <= nxt["from"] + datetime.timedelta(days=60)]
            verdict = (f"✅ 새 SP 확인 ({_xc_d(new_sp[0]['from'])} ~ {_xc_d(new_sp[0]['to'])})" if new_sp
                       else "❌ 확인 필요 — 2024.11.08 이후 DLI 변경: 새 SP 발급 여부")
        else:
            verdict = "✅ 당시 기준 (2024.11.08 이전) — IRCC 계정에서 DLI 변경으로 가능"
        rows.append([prev["school"], nxt["school"], _xc_d(nxt["from"]), verdict])
    if rows:
        if _xc_level(rows):
            groups.append({"level": _xc_level(rows), "title": "학교(DLI) 변경: 새 SP 확인 필요",
                           "columns": ["이전 학교", "새 학교", "새 학교 시작", "판정"], "rows": rows,
                           "checks": ["새 학교 기준으로 발급된 SP(IMM 1442)가 있는지 확인 — 없으면 학업 자격 문제"],
                           "notes": []})
        else:
            oks.append("학교(DLI) 변경")

    # ===== D. 학업 완료·중단 후 신분 =====
    rows, checks = [], []
    for s in dated_studies:
        if s["to"] >= today:
            continue
        sps = [e for e in ents if e["cls"] == "study" and e["from"] <= s["to"] <= e["to"]]
        if not sps:
            continue
        sp_to = max(e["to"] for e in sps)
        nexts = [e["from"] for e in ents if e["from"] > s["to"]] + [a["date"] for a in apps if a["date"] >= s["to"] - datetime.timedelta(days=60)] + \
                [x["from"] for x in studies if x["from"] > s["to"]]
        first = min(nexts) if nexts else None
        name = s["school"] + (f" · {s['program']}" if s["program"] else "")
        if s["status"] == "withdrawn":
            if first and (first - s["to"]).days <= XC_WITHDRAW_DAYS:
                v = f"✅ {XC_WITHDRAW_DAYS}일 이내 다음 신분 ({_xc_d(first)})"
            else:
                v = f"❌ 확인 필요 — 중단 후 {XC_WITHDRAW_DAYS}일 이내 다른 퍼밋 신청 기록 없음 (Restoration 필요 여부)"
                checks.append(f"{name}: 중단일 {_xc_d(s['to'])} 이후 다른 퍼밋 신청 또는 Restoration 여부 확인")
            rows.append([name, _xc_iv((s["from"], s["to"]), today), "중단", _xc_d(sp_to), v])
        elif s["status"] == "completed" and sp_to > s["to"]:
            if first:
                v = f"✅ 완료 후 다음 신분·신청 확인 ({_xc_d(first)})"
            else:
                v = f"⚠️ SP 만료일({_xc_d(sp_to)})이 남아 있어도 완료일 기준 신분 만료 — 이후 체류 신분 확인"
                checks.append(f"{name}: 완료일 {_xc_d(s['to'])} 이후 체류 신분(WP 신청·Visitor Record 등) 확인")
            rows.append([name, _xc_iv((s["from"], s["to"]), today), "완료", _xc_d(sp_to), v])
    if rows:
        lv = _xc_level(rows)
        if lv:
            groups.append({"level": lv, "title": "학업 완료·중단 후 신분 확인",
                           "columns": ["학교·과정", "학업 기간", "상태", "SP 만료", "판정"], "rows": rows,
                           "checks": checks, "notes": ["SP 신분은 서류상 만료일이 아니라 Completion date 기준으로 끝납니다."]})
        else:
            oks.append("학업 완료·중단 후 신분")
    return groups, oks

def xc_analyze(data, today=None):
    """
    AI 추출 결과 → 주제별로 묶은 확인 사항.
    반환: (groups, oks, job_table, doc_rows)
      group = {"level": "red"|"yellow", "title": str, "columns": [...], "rows": [[...], ...],
               "checks": [확인할 것...], "notes": [참고...]}
    """
    today = today or datetime.datetime.now(LOCAL_TZ).date()
    today_p = {"date": today, "prec": "day", "present": False, "invalid": False, "raw": ""}
    docs = data.get("documents") or []
    groups, oks = [], []

    def label(d):
        return f"{XC_DOC_TYPES_KO.get(d.get('doc_type'), '서류')} ({d.get('file', '')})"

    def short(d):
        return XC_DOC_TYPES_KO.get(d.get("doc_type"), "서류")

    def cell(text, marks):
        """값 + 문제 표시. marks: [(level, 사유)]"""
        if not marks:
            return f"{text} ✅" if text not in ("", "-") else (text or "-")
        reds = [m for lv, m in marks if lv == "red"]
        yel = [m for lv, m in marks if lv == "yellow"]
        out = text
        if reds:
            out += " ❌ " + " · ".join(dict.fromkeys(reds))
        if yel:
            out += " ⚠️ " + " · ".join(dict.fromkeys(yel))
        return out

    # ---- 회사 그룹 (AI 판단 + 철자 차이 보정) ----
    gid_of, status_of, evidence_of, names_of = {}, {}, {}, {}
    for gi, grp in enumerate(data.get("companies") or []):
        for n in grp.get("names") or []:
            k = xc_company_key(n)
            if k and k not in gid_of:
                gid_of[k] = gi
                names_of.setdefault(gi, []).append(n)
        status_of[gi] = grp.get("status", "assumed")
        evidence_of[gi] = grp.get("evidence", "")
    next_gid = [len(data.get("companies") or [])]

    def gid(name):
        k = xc_company_key(name)
        if not k:
            return None
        if k in gid_of:
            return gid_of[k]
        for kk, g in gid_of.items():
            if len(k) >= 4 and len(kk) >= 4 and (k in kk or kk in k):
                gid_of[k] = g
                names_of.setdefault(g, []).append(name)
                return g
        g = next_gid[0]; next_gid[0] += 1
        gid_of[k] = g; status_of[g] = "single"; names_of[g] = [name]
        return g

    # ---- 근무 기록 정리 ----
    jobs = []
    for d in docs:
        for j in d.get("jobs") or []:
            jobs.append({"doc": d, "label": label(d), "short": short(d), "employer": j.get("employer") or "",
                         "g": gid(j.get("employer")), "title": j.get("job_title") or "",
                         "title_std": j.get("job_title_standard") or j.get("job_title") or "",
                         "docdate": xc_doc_date(d),
                         "location": j.get("location") or "",
                         "country": j.get("country") or "",
                         "ftype": (j.get("employment_type") or "").lower(),
                         "hours": _xc_num(j.get("hours_per_week")),
                         "on_campus": j.get("on_campus") is True,
                         "s": xc_parse_date(j.get("start"), j.get("start_raw")),
                         "e": xc_parse_date(j.get("end"), j.get("end_raw"))})

    permits = []
    for d in docs:
        p = d.get("permit")
        if p:
            permits.append({"doc": d, "p": p,
                            "vf": xc_parse_date(p.get("valid_from"), p.get("valid_from_raw")),
                            "vt": xc_parse_date(p.get("valid_to"), p.get("valid_to_raw")),
                            "g": gid(p.get("employer")) if p.get("employer") else None})
    closed = [x for x in permits if x["p"].get("is_closed") and x["p"].get("employer")]

    # ---- 같은 회사·같은 직책끼리 묶기 ----
    clusters = []
    for jb in jobs:
        placed = False
        for c in clusters:
            if c["g"] != jb["g"]:
                continue
            if any(x["doc"] is jb["doc"] for x in c["items"]):
                continue
            ref = c["items"][0]
            overlap = not ((ref["s"]["date"] and jb["e"]["date"] and jb["e"]["date"] < ref["s"]["date"]) or
                           (jb["s"]["date"] and ref["e"]["date"] and ref["e"]["date"] < jb["s"]["date"]))
            if _xc_similar(ref["title"], jb["title"], 0.34) or overlap:
                c["items"].append(jb); placed = True; break
        if not placed:
            clusters.append({"g": jb["g"], "items": [jb]})

    job_table = []

    # ---- 1. 회사(근무 이력)별 묶음 ----
    for c in clusters:
        items = c["items"]
        g = c["g"]
        _seen_k, job_names = set(), []
        for x in items:  # 'ABC Corp' / 'ABC Corp.'처럼 표기만 다른 이름은 하나로
            k = xc_company_key(x["employer"])
            if x["employer"] and k not in _seen_k:
                _seen_k.add(k); job_names.append(x["employer"])
        perm = next((pm for pm in closed if pm["g"] == g), None)
        comp = " / ".join(job_names) or "?"
        if perm and xc_company_key(perm["p"]["employer"]) not in {xc_company_key(n) for n in job_names}:
            comp += f" (= {perm['p']['employer']})"
        title_txt = next((x["title"] for x in items if x["title"]), "")
        job_table.append({"회사": comp, "직책": title_txt,
                          **{x["label"]: f"{_xc_fmt(x['s'])} ~ {_xc_fmt(x['e'])}" for x in items}})

        marks = {id(x): {"s": [], "e": [], "t": [], "l": []} for x in items}
        checks, notes, kinds = [], [], []

        def add(x, field, level, reason):
            marks[id(x)][field].append((level, reason))

        for x in items:
            for fld, ko in (("s", "시작일"), ("e", "종료일")):
                if x[fld]["invalid"]:
                    add(x, fld, "red", "없는 날짜")
                    checks.append(f"{x['short']} {ko} 오타 정정 ('{x[fld]['raw']}')")
                    kinds.append("없는 날짜")
            if x["e"]["date"] and _xc_cmp(x["e"], today_p) == 1:
                add(x, "e", "red", "미래 날짜")
                kinds.append("미래 날짜")

        # 퍼밋(클로즈) 조건과 비교
        if perm:
            vf, vt, pp = perm["vf"], perm["vt"], perm["p"]
            for x in items:
                cs = _xc_cmp(x["s"], vf)
                if cs == -1:
                    add(x, "s", "red", "퍼밋 시작 전")
                    checks.append(f"실제 근무 시작일 확인 — {x['short']}에 {_xc_fmt(x['s'])}로 적힘 (퍼밋 시작 {_xc_fmt(vf)} 이전에 근무했는지)")
                    kinds.append("퍼밋 기간과 안 맞음")
                # (같은 달이면 일치로 봄 — 년·월 기준)
                if x["e"]["present"]:
                    # '재직중'은 그 서류를 쓴 시점 기준 → 작성일이 퍼밋 만료 후일 때만 문제
                    if x["docdate"] and _xc_cmp(x["docdate"], vt) == 1:
                        add(x, "e", "red", "작성일 기준 퍼밋 만료 후 재직")
                        kinds.append("퍼밋 기간과 안 맞음")
                        checks.append(f"{x['short']}({_xc_fmt(x['docdate'])} 작성)에 재직중으로 적혀 있는데 퍼밋은 {_xc_fmt(vt)} 만료 — 연장 신청(Maintained status) 여부 확인")
                    elif not x["docdate"] and _xc_cmp(today_p, vt) == 1:
                        add(x, "e", "yellow", "퍼밋 만료일 지남")
                        checks.append(f"{x['short']}엔 재직중으로 적혀 있음 — 퍼밋이 {_xc_fmt(vt)}에 만료됐으니 연장 신청 여부 확인 (서류 작성일 미확인)")
                elif _xc_cmp(x["e"], vt) == 1:
                    add(x, "e", "red", "퍼밋 만료 후")
                    kinds.append("퍼밋 기간과 안 맞음")
                if pp.get("occupation") and x["title"] and not (_xc_similar(pp["occupation"], x["title_std"], 0.34)
                                                                 or _xc_similar(pp["occupation"], x["title"], 0.34)):
                    add(x, "t", "yellow", "퍼밋 직업과 다름")
                    kinds.append("직책 다름")
                if pp.get("location") and x["location"] and not _xc_same_place(pp["location"], x["location"]):
                    add(x, "l", "yellow", "퍼밋 근무지와 다름")
                    kinds.append("근무지 다름")
            other_names = [n for n in job_names if xc_company_key(n) != xc_company_key(pp["employer"])]
            if other_names and status_of.get(g) == "assumed":
                notes.append(f"🟡 퍼밋엔 '{pp['employer']}', 다른 서류엔 '{', '.join(other_names)}'(으)로 적혀 있어 같은 회사로 가정하고 비교했습니다. "
                             f"같은 회사가 맞는지 확인해 주세요. (AI 판단: {evidence_of.get(g, '')})")
            elif other_names and status_of.get(g) == "confirmed":
                notes.append(f"'{pp['employer']}' = '{', '.join(other_names)}' 같은 회사로 확인 (근거: {evidence_of.get(g, '')})")
        else:
            # 클로즈 퍼밋 기간 중 다른 회사 근무
            for pm in closed:
                if not pm["vf"]["date"] or not pm["vt"]["date"]:
                    continue
                for x in items:
                    s = x["s"]["date"]; e = today if x["e"]["present"] else x["e"]["date"]
                    if s and e and s <= pm["vt"]["date"] and e >= pm["vf"]["date"]:
                        add(x, "s", "red", "클로즈 퍼밋 기간 중")
                        kinds.append(f"클로즈 퍼밋({pm['p']['employer']}) 기간 중 다른 회사 근무")
                        checks.append(f"클로즈 퍼밋 기간({_xc_fmt(pm['vf'])} ~ {_xc_fmt(pm['vt'])}) 중 {comp} 근무 여부 확인 — 허가받지 않은 근무로 보일 수 있음")

        # 서류끼리 비교 — [수정] 년·월만 같으면 일치 (일자는 서류마다 적는 방식이 달라 비교하지 않음)
        #                   다수와 다른 서류에만 표시, '재직중'은 그 서류 작성 시점 기준으로 판단
        for fld, ko in (("s", "시작일"), ("e", "종료일")):
            dated = [x for x in items if x[fld]["date"] and not x[fld]["invalid"]]
            pres = [x for x in items if x[fld]["present"]]
            # 한 서류라도 연도만 적혀 있으면 (이력서에 흔함) 연도끼리 비교
            lvl = "year" if any(x[fld]["prec"] == "year" for x in dated) else "month"
            ym = lambda p, _l=lvl: _xc_ym(p, _l)
            if fld == "e":
                # 작성한 달과 같은 달로 종료일이 적혀 있고 다른 서류엔 더 늦은 종료일이 있으면 → 작성 당시 재직중으로 봄
                later = lambda x: any(ym(y["e"]) and ym(x["e"]) and ym(y["e"]) > ym(x["e"]) for y in dated if y is not x)
                as_present = [x for x in dated if lvl == "month" and x["docdate"] and _xc_ym(x["e"]) == _xc_ym(x["docdate"]) and later(x)]
                dated = [x for x in dated if x not in as_present]
                pres = pres + as_present
            by_ym = {}
            for x in dated:
                by_ym.setdefault(ym(x[fld]), []).append(x)
            ref_yms = []
            if len(by_ym) > 1:
                kinds.append("서류마다 다름")
                top = max(len(v) for v in by_ym.values())
                majors = [ym for ym, v in by_ym.items() if len(v) == top]
                if len(majors) == 1:
                    ref = majors[0]; ref_yms = [ref]
                    for ym, v in by_ym.items():
                        if ym != ref:
                            for x in v:
                                add(x, fld, "red", "다른 서류와 다름")
                    outs = [x for ym, v in by_ym.items() if ym != ref for x in v]
                    checks.append(f"{ko}: " + ", ".join(f"{x['short']} {_xc_fmt(x[fld])}" for x in outs) +
                                  f" ↔ 다른 서류 {_xc_key_str(ref)} — 맞는 날짜 확인")
                else:
                    # 동률이면: 이미 다른 이유(미래 날짜·없는 날짜 등)로 틀린 값을 빼고 남은 값이 하나로 모이면 그것을 기준으로
                    clean = [x for x in dated if not any(lv == "red" for lv, _ in marks[id(x)][fld])]
                    clean_yms = {ym(x[fld]) for x in clean}
                    if len(clean_yms) == 1:
                        ref_yms = list(clean_yms)
                    else:
                        ref_yms = list(by_ym)
                        for x in dated:
                            add(x, fld, "red", "서로 다름")
                    checks.append(f"서류마다 {ko}이 다름 — 맞는 날짜로 통일 (" +
                                  ", ".join(f"{x['short']} {_xc_fmt(x[fld])}" for x in dated) + ")")
            elif by_ym:
                ref_yms = list(by_ym)
            if fld == "e" and pres and ref_yms:
                ref_end = max(ref_yms)
                for x in pres:
                    dd = _xc_ym(x["docdate"], lvl) if x["docdate"] else None
                    if dd is None:
                        if x["e"]["present"]:
                            add(x, "e", "yellow", "작성일 확인")
                            checks.append(f"{x['short']}엔 재직중, 다른 서류엔 종료 {_xc_key_str(ref_end)} — {x['short']} 작성 시점 확인")
                    elif ref_end < dd:
                        add(x, "e", "red", "작성일엔 이미 퇴사")
                        kinds.append("서류마다 다름")
                        checks.append(f"{x['short']}({_xc_key_str(dd)} 작성)엔 재직중인데 다른 서류엔 {_xc_key_str(ref_end)}에 종료 — 확인")

        # 종료일 관련 확인 문구 (미래·퍼밋 만료 후를 한 줄로)
        for x in items:
            rs = [r for lv, r in marks[id(x)]["e"] if r in ("미래 날짜", "퍼밋 만료 후")]
            if rs:
                why = []
                if "미래 날짜" in rs:
                    why.append("미래 날짜")
                if "퍼밋 만료 후" in rs:
                    why.append(f"퍼밋 만료 {_xc_fmt(perm['vt'])} 이후" if perm else "퍼밋 만료 후")
                tip = "재직 중이면 Present로" if "미래 날짜" in rs else "연장 신청(Maintained status) 여부 확인"
                checks.append(f"{x['short']} 종료일 {_xc_fmt(x['e'])} 오기인지 확인 ({', '.join(why)} · {tip})")
        # 직책: AI가 약어를 풀어 표준 직업명으로 바꾼 값으로 비교, 다수와 다른 것만 표시
        def _majority_outliers(vals, same_fn):
            buckets = []
            for x, v in vals:
                for b in buckets:
                    if same_fn(b[0][1], v):
                        b.append((x, v)); break
                else:
                    buckets.append([(x, v)])
            if len(buckets) < 2:
                return None, []
            top = max(len(b) for b in buckets)
            majors = [b for b in buckets if len(b) == top]
            if len(majors) == 1:
                return majors[0], [xv for b in buckets if b is not majors[0] for xv in b]
            return None, [xv for b in buckets for xv in b]
        tvals = [(x, x["title_std"]) for x in items if x["title_std"]]
        major, outs = _majority_outliers(tvals, lambda a, b: _xc_similar(a, b, 0.5))
        if outs:
            kinds.append("직책 다름")
            for x, v in outs:
                add(x, "t", "yellow", "다른 서류와 다름" if major else "서로 다름")
            checks.append("직책: " + ", ".join(f"{x['short']} '{x['title']}'" for x, v in outs) +
                          (f" ↔ 다른 서류 '{major[0][0]['title']}'" if major else "") + " — 같은 직업인지 확인")
        # 근무지: 도시가 다를 때만 (주·나라만 적힌 것은 문제 아님)
        lvals = [(x, _xc_city_tokens(x["location"])) for x in items if _xc_city_tokens(x["location"])]
        major, outs = _majority_outliers(lvals, lambda a, b: bool(a & b))
        if outs:
            kinds.append("근무지 다름")
            for x, v in outs:
                add(x, "l", "yellow", "다른 서류와 다름" if major else "서로 다름")
            checks.append("근무지: " + ", ".join(f"{x['short']} '{x['location']}'" for x, v in outs) +
                          (f" ↔ 다른 서류 '{major[0][0]['location']}'" if major else "") + " — 실제 근무 도시 확인")
        if any(r == "퍼밋 직업과 다름" for x in items for lv, r in marks[id(x)]["t"]):
            checks.append(f"퍼밋 직업({perm['p']['occupation']})과 같은 일인지 확인")
        if any(r == "퍼밋 근무지와 다름" for x in items for lv, r in marks[id(x)]["l"]):
            checks.append(f"퍼밋 근무지({perm['p']['location']})와 같은 곳인지 확인")

        has_issue = any(marks[id(x)][f] for x in items for f in marks[id(x)])
        if not has_issue and not notes:
            if len(items) > 1 or perm:
                oks.append(f"{comp} 근무기간")
            continue
        level = "red" if any(lv == "red" for x in items for f in marks[id(x)] for lv, _ in marks[id(x)][f]) else "yellow"
        show_t = any(marks[id(x)]["t"] for x in items)
        show_l = any(marks[id(x)]["l"] for x in items)
        cols = ["서류", "시작", "종료"] + (["직책"] if show_t else []) + (["근무지"] if show_l else [])
        rows = []
        if perm:
            r = [f"{short(perm['doc'])} (기준)", _xc_fmt(perm["vf"]), _xc_fmt(perm["vt"])]
            if show_t: r.append(perm["p"].get("occupation") or "-")
            if show_l: r.append(perm["p"].get("location") or "-")
            rows.append(r)
        for x in items:
            mk = marks[id(x)]
            fv = lambda p: p["raw"] if p["invalid"] else _xc_fmt(p)
            r = [x["label"], cell(fv(x["s"]), mk["s"]), cell(fv(x["e"]), mk["e"])]
            if show_t: r.append(cell(x["title"] or "-", mk["t"]))
            if show_l: r.append(cell(x["location"] or "-", mk["l"]))
            rows.append(r)
        kinds_u = list(dict.fromkeys(kinds))
        groups.append({"level": level, "title": f"{comp} 근무기간" + (f": {', '.join(kinds_u)}" if kinds_u else ": 확인 필요"),
                       "columns": cols, "rows": rows, "checks": list(dict.fromkeys(checks)), "notes": notes})

    # ---- 2. 클로즈 퍼밋 고용주와 맞는 근무 기록이 없음 ----
    for pm in closed:
        if not any(c["g"] == pm["g"] for c in clusters):
            groups.append({"level": "yellow", "title": f"퍼밋 고용주 '{pm['p']['employer']}'의 근무 기록을 찾지 못함",
                           "columns": ["서류", "회사"],
                           "rows": [[f"{short(pm['doc'])} (기준)", pm["p"]["employer"]]] + [[x["label"], x["employer"]] for x in jobs],
                           "checks": ["운영명(상호)으로 적혀 있다면 같은 회사인지 확인", "퍼밋 회사에서 실제로 근무 중인지 확인"],
                           "notes": []})

    # ---- 3. 퍼밋 정보 (퍼밋 자체 날짜 오류 + 다른 서류에 적힌 퍼밋 정보) ----
    for pm in permits:
        pp = pm["p"]
        marks_rows, checks = [], []
        base_marks = {"vf": [], "vt": []}
        for fld, ko in (("vf", "시작일"), ("vt", "만료일")):
            if pm[fld]["invalid"]:
                base_marks[fld].append(("red", "읽을 수 없음"))
                checks.append(f"퍼밋 {ko} 원본 확인 ('{pm[fld]['raw']}')")
        for d in docs:
            for m in d.get("permits_mentioned") or []:
                if (m.get("permit_type") or "").split()[0:1] != (pp.get("permit_type") or "").split()[0:1]:
                    continue
                mk = {"vf": [], "vt": [], "emp": []}
                a_f = xc_parse_date(m.get("valid_from"), m.get("valid_from_raw"))
                a_t = xc_parse_date(m.get("valid_to"), m.get("valid_to_raw"))
                for fld, a, ko in (("vf", a_f, "시작일"), ("vt", a_t, "만료일")):
                    if a["invalid"]:
                        mk[fld].append(("red", "없는 날짜"))
                        checks.append(f"{short(d)}에 적힌 퍼밋 {ko} 오타 정정 ('{a['raw']}')")
                    elif _xc_cmp(a, pm[fld]) not in (0, None, "same_month"):
                        mk[fld].append(("red", "퍼밋과 다름"))
                        checks.append(f"{short(d)}에 적힌 퍼밋 {ko} 정정 ({_xc_fmt(a)} → 퍼밋 {_xc_fmt(pm[fld])})")
                if m.get("employer") and pp.get("employer") and gid(m["employer"]) != gid(pp["employer"]):
                    mk["emp"].append(("yellow", "퍼밋과 다름"))
                    checks.append(f"{short(d)}에 적힌 퍼밋 고용주 확인 ('{m['employer']}' vs 퍼밋 '{pp['employer']}')")
                if any(mk.values()):
                    marks_rows.append([label(d), cell(_xc_fmt(a_f), mk["vf"]), cell(_xc_fmt(a_t), mk["vt"]),
                                       cell(m.get("employer") or "-", mk["emp"])])
        if marks_rows or any(base_marks.values()):
            level = "red" if any("❌" in c for r in marks_rows for c in r) or any(base_marks.values()) else "yellow"
            base = [f"{short(pm['doc'])} (기준)", cell(_xc_fmt(pm["vf"]), base_marks["vf"]).replace(" ✅", ""),
                    cell(_xc_fmt(pm["vt"]), base_marks["vt"]).replace(" ✅", ""), pp.get("employer") or "-"]
            what = "다른 서류에 다르게 적힘" if marks_rows else "날짜 확인 필요"
            groups.append({"level": level, "title": f"{pp.get('permit_type') or '퍼밋'} 정보: {what}",
                           "columns": ["서류", "시작", "만료", "고용주"], "rows": [base] + marks_rows,
                           "checks": list(dict.fromkeys(checks)), "notes": []})
        elif any(d.get("permits_mentioned") for d in docs):
            oks.append("퍼밋 기간")

    # ---- 4. 신원 정보 ----
    def norm_name(n):
        return " ".join(sorted(re.findall(r"[a-z가-힣]+", (n or "").lower())))
    fields = (("person_name", "이름", norm_name),
              ("dob", "생년월일", lambda v: re.sub(r"\D", "", v or "")),
              ("passport_no", "여권번호", lambda v: re.sub(r"[^A-Z0-9]", "", (v or "").upper())))
    bad_fields = []
    for f, ko, nf in fields:
        vals = {nf(d.get(f)) for d in docs if d.get(f) and nf(d.get(f))}
        if len(vals) > 1:
            bad_fields.append((f, ko, nf))
        elif sum(1 for d in docs if d.get(f)) >= 2:
            oks.append(ko)
    if bad_fields:
        rows = []
        for d in docs:
            if not any(d.get(f) for f, _, _ in bad_fields):
                continue
            r = [label(d)]
            for f, ko, nf in bad_fields:
                vals = [nf(x.get(f)) for x in docs if x.get(f)]
                common = max(set(vals), key=vals.count) if vals else ""
                v = d.get(f) or "-"
                r.append(v if (not d.get(f) or nf(v) == common and vals.count(common) > 1) else f"{v} ❌")
            rows.append(r)
        groups.append({"level": "red", "title": f"신원 정보: {', '.join(ko for _, ko, _ in bad_fields)}이(가) 서류마다 다름",
                       "columns": ["서류"] + [ko for _, ko, _ in bad_fields], "rows": rows,
                       "checks": [f"{ko} 확인 — 여권 기준으로 정정" for _, ko, _ in bad_fields] +
                                 (["다른 사람 서류가 섞였는지 확인"] if any(f == "person_name" for f, _, _ in bad_fields) else []),
                       "notes": []})

    # ---- 5. 날짜별 신분 규정 (SP 근무시간·WP 소지자 학업·학교 변경·완료/중단 후 신분) ----
    s_groups, s_oks = xc_status_checks(docs, clusters, permits, today)
    groups += s_groups
    oks += s_oks

    groups.sort(key=lambda g: 0 if g["level"] == "red" else 1)
    doc_rows = [{"서류": label(d), "이름": d.get("person_name") or "", "생년월일": d.get("dob") or "",
                 "여권번호": d.get("passport_no") or "", "근무 기록 수": len(d.get("jobs") or []),
                 "학업 기록 수": len(d.get("studies") or []), "신청 기록 수": len(d.get("applications") or []),
                 "퍼밋": (f"{d['permit'].get('permit_type','')} · {'클로즈' if d['permit'].get('is_closed') else ('오픈' if d['permit'].get('is_closed') is False else '?')}"
                          f" · {d['permit'].get('employer') or ''} · {d['permit'].get('valid_from_raw') or ''} ~ {d['permit'].get('valid_to_raw') or ''}")
                         if d.get("permit") else ""} for d in docs]
    return groups, oks, job_table, doc_rows

def xc_md_table(cols, rows):
    esc = lambda v: str(v).replace("|", "\\|").replace("\n", " ")
    out = "| " + " | ".join(esc(c) for c in cols) + " |\n|" + "---|" * len(cols) + "\n"
    for r in rows:
        out += "| " + " | ".join(esc(c) for c in r) + " |\n"
    return out

def xc_summary_text(groups, oks, client=""):
    today = datetime.datetime.now(LOCAL_TZ).strftime("%Y.%m.%d")
    lines = [f"[서류 정보 일치 확인] {client} ({today})".replace("  ", " "), ""]
    if not groups:
        lines.append("■ 서류끼리 다른 부분 없음")
    for i, g in enumerate(groups, 1):
        lines.append(f"{'🔴' if g['level'] == 'red' else '🟡'} {i}. {g['title']}")
        cols = g["columns"]
        for r in g["rows"]:
            lines.append("   - " + r[0] + ": " + " / ".join(f"{c} {v}" for c, v in zip(cols[1:], r[1:])))
        for n in g["notes"]:
            lines.append("   " + n)
        if g["checks"]:
            lines.append("   [확인할 것]")
            for c in g["checks"]:
                lines.append(f"    · {c}")
        lines.append("")
    if oks:
        lines.append("✅ 일치: " + " · ".join(oks))
    return "\n".join(lines)

def xc_run(files):
    parts, warns = qa_batch_process_client_files(files)
    if not parts:
        return None, warns
    resp = safe_generate_content([XC_PROMPT] + parts, json_mode=True, thinking=THINKING_LEVEL)
    data = parse_json_response(resp.text)
    return data, warns


# ==========================================
# 6. Streamlit 네비게이션 및 UI 구성
# ==========================================
MENU_1 = "🍁 IMM5476 자동 작성"
MENU_2 = "✈️ 한부모 동의서 자동 작성"
MENU_3 = "📋 IMM서류 정보 정리"
MENU_4 = "🏷️ CRM 파일명 생성 및 묶기/분할"
MENU_5 = "📝 질문지 기존 정보 기입"
MENU_6 = "🔍 서류 정보 일치 확인"
MENU_7 = "🧮 주정부 이민 점수 계산기"

st.sidebar.title("🦅 CanNest Tool")
# [수정] 일부 서버 환경에서 라디오 버튼 부품(Radio.js)을 불러오지 못해 메뉴가 안 보이는 문제가 있어
# 일반 버튼으로 메뉴를 구성 (선택된 메뉴는 진한 색으로 표시)
ALL_MENUS = [MENU_1, MENU_2, MENU_3, MENU_4, MENU_5, MENU_6, MENU_7]
st.session_state.setdefault("app_mode", MENU_1)
st.sidebar.caption("원하시는 업무 도구를 선택하세요")
for _m in ALL_MENUS:
    if st.sidebar.button(_m, key=f"menu_btn_{_m}", **_WIDE,
                         type="primary" if st.session_state.app_mode == _m else "secondary"):
        if _m != st.session_state.app_mode:
            # [수정] 다른 메뉴로 가면 메뉴 4의 변환 결과 파일(용량 큼)을 메모리에서 비움
            st.session_state.analysis_results = None
            free_memory()
        st.session_state.app_mode = _m
        st.rerun()
app_mode = st.session_state.app_mode

# ------------------------------------------
# 메뉴 1: IMM5476 자동 작성
# ------------------------------------------
if app_mode == MENU_1:
  st.title(MENU_1)
  if "extracted_5476" not in st.session_state:
    st.session_state.extracted_5476 = None

  template_5476_bytes = get_preloaded_file_bytes(
      ["imm5476_template.pdf", "imm5476_template.pdf.pdf"]
  )

  if template_5476_bytes:
    st.success("✅ 사내 표준 'IMM5476' 양식이 자동으로 로드되었습니다.")
  else:
    st.error(
        "⚠️ GitHub에 'imm5476_template.pdf' 파일이 없습니다. 수동으로"
        " 업로드해 주세요."
    )
    template_file = st.file_uploader(
        "IMM5476 템플릿 PDF 선택", type=["pdf"], key="template_5476"
    )
    if template_file:
      template_5476_bytes = template_file.getvalue()

  st.markdown("---")
  client_file = st.file_uploader(
      "1. 손님 여권 또는 퍼밋",
      type=[
          "jpg",
          "jpeg",
          "png",
          "pdf",
          "heic",
          "HEIC",
          "docx",
          "DOCX",
          "doc",
          "DOC",
      ],
      key="client_5476",
  )

  if client_file and st.button("정보 추출하기", use_container_width=True):
    with st.spinner("서류 분석 중입니다. 잠시만 기다려 주세요..."):
      extracted = extract_imm5476_info(
          process_uploaded_file_to_image(client_file)
      )
      free_memory()
      if extracted:
        st.session_state.extracted_5476 = extracted
        st.success("정보 추출이 완료되었습니다.")

  if st.session_state.extracted_5476:
    data = st.session_state.extracted_5476
    c1, c2 = st.columns(2)
    with c1:
      surname = st.text_input("성 (Surname)", data.get("surname", ""))
      dob = st.text_input("생년월일", data.get("dob", ""))
      # 💡 UI 렌더링 시 AI 추출 이메일 값 연동
      email = st.text_input("이메일 주소", data.get("email", ""))
    with c2:
      given = st.text_input("이름 (Given Name)", data.get("given_name", ""))
      uci = st.text_input("UCI", data.get("uci", ""))
      sign_date = st.date_input("서명날짜", datetime.date.today())

    # 💡 UI 렌더링 시 AI 추출 주소/번호 값 연동
    address_phone = st.text_input(
        "주소 또는 전화번호 (이메일이 없는 미성년자/신청자용)",
        value=data.get("address_phone", ""),
        placeholder="예: 2301-6658 Dow Ave, Burnaby BC V5H 0C7",
    )

    if st.button("문서 생성 및 다운로드", type="primary"):
      if not template_5476_bytes:
        st.error("템플릿 파일이 없습니다.")
      else:
        final_data = {
            "surname": surname,
            "given_name": given,
            "dob": dob,
            "uci": uci,
            "email": email,
            "address_phone": address_phone,
            "signDate": sign_date.strftime("%Y-%m-%d"),
        }
        pdf_out = fill_imm5476(template_5476_bytes, final_data)
        safe_download_button(
            "📥 다운로드",
            pdf_out,
            file_name=f"IMM5476_{surname}_{given}.pdf",
            mime="application/pdf",
        )

    st.markdown("---")
    if st.button(
        "🔄 전체 리셋",
        type="secondary",
        use_container_width=True,
        key="reset_btn_m1",
    ):
      for key in list(st.session_state.keys()):
        if key not in ("password_correct", "app_mode"):  # 로그인·현재 메뉴는 유지
          del st.session_state[key]
      st.rerun()

# ------------------------------------------
# 메뉴 2: 한부모 동의서 자동 작성
# ------------------------------------------
elif app_mode == MENU_2:
  st.title(MENU_2)
  if "consent_non_acc" not in st.session_state:
    st.session_state.consent_non_acc = {}
  if "consent_family" not in st.session_state:
    st.session_state.consent_family = []

  consent_template_bytes = get_preloaded_file_bytes(
      ["consent_template.pdf", "consent_template.pdf.pdf"]
  )

  if consent_template_bytes:
    st.success("✅ 사내 표준 '한부모 동의서' 양식이 자동으로 로드되었습니다.")
  else:
    st.error(
        "⚠️ GitHub에 'consent_template.pdf' 파일이 없습니다. 수동으로"
        " 업로드해 주세요."
    )
    consent_template = st.file_uploader("동의서 양식 선택", type=["pdf"])
    if consent_template:
      consent_template_bytes = consent_template.getvalue()

  st.markdown("---")
  c1, c2 = st.columns(2)
  with c1:
    non_acc_file = st.file_uploader(
        "비동반 부모님 여권 (1장)",
        type=[
            "jpg",
            "jpeg",
            "png",
            "pdf",
            "heic",
            "HEIC",
            "docx",
            "DOCX",
            "doc",
            "DOC",
        ],
    )
  with c2:
    family_files = st.file_uploader(
        "동반 부모/자녀 여권",
        type=[
            "jpg",
            "jpeg",
            "png",
            "pdf",
            "heic",
            "HEIC",
            "docx",
            "DOCX",
            "doc",
            "DOC",
        ],
        accept_multiple_files=True,
    )

  if st.button(
      "여권 정보 추출하기", type="primary", use_container_width=True
  ):
    images = []
    has_non_acc = bool(non_acc_file)
    if non_acc_file:
      images.append(process_uploaded_file_to_image(non_acc_file))
    if family_files:
      images.extend(
          [process_uploaded_file_to_image(f) for f in family_files]
      )

    if images:
      with st.spinner(
          "여권 정보를 분석 중입니다. 잠시만 기다려 주세요..."
      ):
        res = extract_all_passports_batch(has_non_acc, images)
        del images
        free_memory()
        if res:
          st.session_state.consent_non_acc = (
              res.get("non_accompanying_parent", {}) or {}
          )
          st.session_state.consent_family = (
              res.get("family_members", []) or []
          )
          st.success("여권 정보 추출이 완료되었습니다.")

  non_acc_data = st.session_state.consent_non_acc
  non_acc_name = st.text_input(
      "비동반 부모 성명",
      format_full_name(
          non_acc_data.get("surname", ""),
          non_acc_data.get("given_name", ""),
      ),
  )
  non_acc_address = st.text_input("주소")
  ca, cb = st.columns(2)
  with ca:
    non_acc_phone = st.text_input("전화번호")
  with cb:
    non_acc_email = st.text_input("이메일")

  acc_parents = [
      p
      for p in st.session_state.consent_family
      if not is_minor(p.get("dob", ""))
  ]
  children_list = [
      p for p in st.session_state.consent_family if is_minor(p.get("dob", ""))
  ]

  acc_name, acc_passport, acc_rel = "", "", "Mother"
  if acc_parents:
    p = acc_parents[0]
    acc_name = format_full_name(p.get("surname", ""), p.get("given_name", ""))
    acc_passport = p.get("passport_number", "")
    acc_rel = "Mother" if p.get("gender") == "F" else "Father"

  cp1, cp2, cp3 = st.columns(3)
  with cp1:
    acc_name = st.text_input("동반 부모 성명", acc_name)
  with cp2:
    acc_rel = st.selectbox(
        "관계",
        ["Mother", "Father"],
        index=0 if acc_rel == "Mother" else 1,
    )
  with cp3:
    acc_passport = st.text_input("여권번호", acc_passport)

  final_children = []
  for idx, c in enumerate(children_list):
    cc1, cc2 = st.columns(2)
    with cc1:
      n = st.text_input(
          f"자녀{idx+1} 성명",
          format_full_name(c.get("surname", ""), c.get("given_name", "")),
      )
    with cc2:
      d = st.text_input(f"자녀{idx+1} 생일", c.get("dob", "").replace("-", "/"))
    final_children.append({"name": n, "dob": d})

  if not children_list:
    cc1, cc2 = st.columns(2)
    with cc1:
      n = st.text_input("자녀 성명")
    with cc2:
      d = st.text_input("자녀 생일")
    if n:
      final_children.append({"name": n, "dob": d})

  trip_address = st.text_input("현지 주소")
  ct1, ct2 = st.columns(2)
  with ct1:
    trip_phone = st.text_input("현지 전화")
  with ct2:
    trip_email = st.text_input("현지 이메일")

  trip_date = st.text_input(
      "여행 기간 (Travel Date)",
      placeholder="예: 2026/09/01 ~ 2026/09/30 또는 August 2026",
  )

  sign_date_str = st.date_input("서명일", datetime.date.today()).strftime(
      "%Y/%m/%d"
  )

  if st.button("문서 생성 및 다운로드", type="primary"):
    if not consent_template_bytes:
      st.error("양식 파일이 없습니다.")
    else:
      data_consent = {
          "non_acc_name": non_acc_name,
          "non_acc_address": non_acc_address,
          "non_acc_phone": non_acc_phone,
          "non_acc_email": non_acc_email,
          "children": final_children,
          "acc_name": acc_name,
          "acc_relationship": acc_rel,
          "acc_passport": acc_passport,
          "trip_address": trip_address,
          "trip_phone": trip_phone,
          "trip_email": trip_email,
          "trip_date": trip_date,
          "sign_date": sign_date_str,
      }
      pdf_out = fill_consent_letter(consent_template_bytes, data_consent)

      crm_name = "NAME"
      if non_acc_name:
        if re.search(r"[가-힣]", non_acc_name):
          crm_name = non_acc_name.replace(" ", "")
        else:
          parts = non_acc_name.strip().split()
          if parts:
            crm_name = parts[0].capitalize()

      download_file_name = (
          f"{crm_name}_Consent Letter for Children Travelling Abroad.pdf"
      )

      safe_download_button(
          "📥 다운로드", pdf_out, download_file_name, "application/pdf"
      )

  st.markdown("---")
  if st.button(
      "🔄 전체 리셋",
      type="secondary",
      use_container_width=True,
      key="reset_btn_m2",
  ):
    for key in list(st.session_state.keys()):
      if key not in ("password_correct", "app_mode"):  # 로그인·현재 메뉴는 유지
        del st.session_state[key]
    st.rerun()

# ------------------------------------------
# 메뉴 3: 이민서류 정보 정리 (Case File Prep)
# ------------------------------------------
elif app_mode == MENU_3:
  st.title(MENU_3)

  if "prep_result" not in st.session_state:
    st.session_state.prep_result = None

  st.subheader("1. 대상 서식 (IMM PDF)")

  form_map = {
      "직접 파일 업로드 (기타 서식)": None,
      "IMM1294 (SP-OUTSIDE)": "imm1294.pdf",
      "IMM1295 (WP-OUTSIDE)": "imm1295.pdf",
      "IMM5708 (VR-INSIDE)": "imm5708.pdf",
      "IMM5709 (SP-INSIDE)": "imm5709.pdf",
      "IMM5710 (WP-INSIDE)": "imm5710.pdf",
  }

  selected_form = st.selectbox("📌 템플릿 서식 선택", list(form_map.keys()))

  tmpl_bytes = None

  if form_map[selected_form] is not None:
    file_path = form_map[selected_form]
    tmpl_bytes = load_pdf_bytes_cached(file_path)
    if tmpl_bytes:
      st.success(f"✅ '{selected_form}' 양식이 자동으로 로드되었습니다.")
    else:
      st.error(
          f"⚠️ {file_path} 파일이 서버에 없습니다. 파일 업로드 상태를"
          " 확인해 주세요."
      )
  else:
    tmpl_prep_file = st.file_uploader(
        "빈 IMM 서식 (반드시 Print to PDF로 평탄화된 파일)",
        type=["pdf"],
        key="case_tmpl",
    )
    if tmpl_prep_file:
      tmpl_bytes = tmpl_prep_file.getvalue()

  st.markdown("---")
  st.subheader("2. 손님 제출 서류 (복수 선택 가능)")
  client_prep_files = st.file_uploader(
      "질문지, 여권, 퍼밋 등 서류 선택",
      type=[
          "jpg",
          "jpeg",
          "png",
          "pdf",
          "heic",
          "HEIC",
          "docx",
          "DOCX",
          "doc",
          "DOC",
      ],
      accept_multiple_files=True,
      key="case_client_docs",
  )

  if st.button(
      "서류 정보 정리하기", type="primary", use_container_width=True
  ):
    if tmpl_bytes is None:
      st.warning(
          "1번 단계에서 서식이 정상적으로 선택되거나 업로드되지 않았습니다."
      )
    elif not client_prep_files:
      st.warning("2번 단계에서 손님 서류를 1개 이상 올려주세요.")
    else:
      with st.spinner(
          "서류를 대조하여 정보 및 불일치 항목을 확인 중입니다. 잠시만"
          " 기다려 주세요..."
      ):
        res = extract_case_prep_info(tmpl_bytes, client_prep_files)
        free_memory()
        if res:
          st.session_state.prep_result = res
          st.success("서류 정보 정리가 완료되었습니다.")

  if st.session_state.prep_result:
    st.markdown("---")
    st.subheader("3. 정리된 정보 결과")

    parsed = st.session_state.prep_result
    sections = parsed.get("sections", [])

    if not sections:
      st.error(
          "서식에서 분석할 항목을 찾지 못했습니다. (파일이 평탄화된 PDF인지"
          " 확인해 주세요)"
      )
    else:
      full_text_list = []
      for sec in sections:
        sec_name = sec.get("section", "기타 항목")
        st.write(f"### 📌 {sec_name}")
        full_text_list.append(f"[{sec_name}]")

        table_data = []
        prev_group = None
        for f in sec.get("fields", []):
          field_lbl = f.get("field", "")
          val = f.get("value", "")
          src = f.get("source", "")

          group_match = re.match(
              r"^(.*?\bEntry\s*\d+)", field_lbl, re.IGNORECASE
          )
          curr_group = (
              group_match.group(1).strip() if group_match else None
          )

          if prev_group and curr_group and prev_group != curr_group:
            table_data.append({
                "항목 (Field)": "──────────",
                "추출값 (Value)": "──────────",
                "출처 (Source)": "──────────",
            })
            full_text_list.append("")

          prev_group = curr_group

          if not val:
            display_val = "⚠️ 확인 필요 (미발견)"
            full_text_list.append(f"{field_lbl}: (확인 필요)")
          else:
            display_val = val
            full_text_list.append(f"{field_lbl}: {val}")

          table_data.append({
              "항목 (Field)": field_lbl,
              "추출값 (Value)": display_val,
              "출처 (Source)": src if src else "-",
          })

        st.table(table_data)
        full_text_list.append("")

      st.markdown("#### 📋 한눈에 복사하기")
      st.text_area(
          "아래 텍스트를 복사하여 서식에 옮겨 적으세요",
          value="\n".join(full_text_list),
          height=250,
      )

      if st.button("＋ 새 케이스 정리하기"):
        st.session_state.prep_result = None
        st.rerun()

# ------------------------------------------
# 메뉴 4: CRM 파일명 자동 생성 및 묶기/분할
# ------------------------------------------
elif app_mode == MENU_4:
  st.title(MENU_4)
  st.caption(
      "개별 낱장 이미지, 여러 장짜리 통짜 PDF, MS Word 서류 등을 섞어서 올려도"
      " AI가 알아서 문서 단위로 묶거나 분할하여 CRM 파일명으로 최적화합니다."
  )

  if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = str(uuid.uuid4())
  if "analysis_results" not in st.session_state:
    st.session_state.analysis_results = None

  uploaded_files = st.file_uploader(
      "서류 업로드 (복수 선택 가능)",
      type=[
          "jpg",
          "jpeg",
          "png",
          "pdf",
          "heic",
          "HEIC",
          "docx",
          "DOCX",
          "doc",
          "DOC",
      ],
      accept_multiple_files=True,
      key=st.session_state.uploader_key,
  )
  crm_default_name = ""

  if uploaded_files:
    if st.button(
        "서류 분석 및 묶기/분할 시작",
        type="primary",
        use_container_width=True,
    ):
      results = []
      status_text = st.empty()
      progress_bar = st.progress(0)

      status_text.text("1. 전체 서류 페이지 스캔 및 미리보기 생성 중...")

      global_pages = []
      page_counter = 1

      # [수정] 장수에 맞춰 미리보기 크기 결정 (40장 이하는 기존과 동일)
      total_pages = count_total_pages(uploaded_files)
      prev_zoom, prev_quality, prev_max_dim = crm_preview_settings(min(total_pages, CRM_MAX_PAGES))

      for file in uploaded_files:
        file_bytes = file.getvalue()
        mime_type = file.type if file.type else "application/pdf"
        fname_lower = file.name.lower()

        word_pdf = None
        if fname_lower.endswith((".doc", ".docx")):
          word_pdf, _how = word_to_pdf_bytes(file_bytes, file.name)
          if _how == "basic":
            st.caption(f"ℹ️ {file.name}: 서버에 LibreOffice가 없어 간이 변환했습니다 (로고·그림 제외).")

        if word_pdf:
          # [수정] Word를 실제 PDF로 바꾼 뒤 PDF와 똑같이 처리 (AI도 실제 페이지 모양을 보고 분류)
          text_content = read_word_document_text(file_bytes, file.name)
          wdoc = fitz.open(stream=word_pdf, filetype="pdf")
          for i in range(len(wdoc)):
            if page_counter > CRM_MAX_PAGES:
              break
            pix = wdoc.load_page(i).get_pixmap(matrix=fitz.Matrix(prev_zoom, prev_zoom))
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=prev_quality)
            global_pages.append({
                "global_idx": page_counter,
                "original_name": file.name,
                "mime_type": "application/pdf",
                "file_bytes": word_pdf,
                "pdf_page_idx": i,
                "preview_bytes": buf.getvalue(),
                "is_word": True,
                "word_text": text_content,
                "word_orig_bytes": file_bytes,  # 이력서는 원본 Word 그대로 내려주기 위함
                "word_orig_mime": mime_type,
            })
            page_counter += 1
          wdoc.close()
        elif fname_lower.endswith((".doc", ".docx")):
          if page_counter > CRM_MAX_PAGES:
            continue
          text_content = read_word_document_text(file_bytes, file.name)
          img = Image.new("RGB", (800, 1000), color=(255, 255, 255))
          draw = ImageDraw.Draw(img)
          disp_text = f"[Word File: {file.name}]\n\n" + (
              text_content[:800] if text_content else "Word Document"
          )
          draw.text((40, 40), disp_text, fill=(0, 0, 0))

          buf = io.BytesIO()
          img.save(buf, format="JPEG", quality=60)

          global_pages.append({
              "global_idx": page_counter,
              "original_name": file.name,
              "mime_type": mime_type,
              "file_bytes": file_bytes,
              "pdf_page_idx": 0,
              "preview_bytes": buf.getvalue(),
              "is_word": True,
              "word_text": text_content,
          })
          page_counter += 1
        elif "pdf" in mime_type.lower() or fname_lower.endswith(".pdf"):
          doc = fitz.open(stream=file_bytes, filetype="pdf")

          for i in range(len(doc)):
            if page_counter > CRM_MAX_PAGES:
              break

            page = doc.load_page(i)
            pix = page.get_pixmap(matrix=fitz.Matrix(prev_zoom, prev_zoom))
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=prev_quality)

            global_pages.append({
                "global_idx": page_counter,
                "original_name": file.name,
                "mime_type": mime_type,
                "file_bytes": file_bytes,
                "pdf_page_idx": i,
                "preview_bytes": buf.getvalue(),
                "is_word": False,
            })
            page_counter += 1
          doc.close()
        else:
          if page_counter > CRM_MAX_PAGES:
            continue
          # [수정] 원본 크기로 펼치고 복사본까지 만들던 것을 → 처음부터 미리보기 크기로 읽음
          preview = open_image_small(file_bytes, prev_max_dim)
          buf = io.BytesIO()
          preview.save(buf, format="JPEG", quality=prev_quality)
          del preview

          global_pages.append({
              "global_idx": page_counter,
              "original_name": file.name,
              "mime_type": mime_type,
              "file_bytes": file_bytes,
              "pdf_page_idx": 0,
              "preview_bytes": buf.getvalue(),
              "is_word": False,
          })
          page_counter += 1

      if total_pages > CRM_MAX_PAGES:
        st.warning(
            f"⚠️ 업로드된 총 페이지 수({total_pages}장)가 {CRM_MAX_PAGES}장을 초과하여,"
            f" 앞의 {CRM_MAX_PAGES}장까지만 분석 및 병합합니다. 나머지는 따로 올려주세요."
        )
      shrink_previews_to_fit(global_pages)

      status_text.text(
          f"2. AI가 {len(global_pages)}페이지의 문맥을 분석하여 연관 서류를 묶거나 나누는"
          " 중입니다... (페이지가 많을수록 오래 걸립니다)"
      )

      if crm_default_name:
        missing_name_rule = ("Rule 1-B (Missing name): If a document does not show the client's name, use '"
                             + crm_default_name + "' as the name. NEVER write 'Unknown'.")
      else:
        missing_name_rule = ("Rule 1-B (Missing name): If a document does not show any name, use the name found on the"
                             " other uploaded documents of the same client. Only if no name is found anywhere, write 'Unknown'.")
      prompt = f"""
            You are an expert AI document classifier for a Canadian immigration firm.
            I am providing {len(global_pages)} pages of documents uploaded by a client. 

            Your task:
            1. Read ALL pages carefully.
            2. GROUP the pages that logically belong to the SAME document type for the SAME client. 
               *CRITICAL MERGE RULE 1 (Passport)*: If you see multiple passports for the same person, SEPARATE them into Old Passport and New Passport by checking the expiry dates. Any stamp or visa pages MUST be merged with the correct passport based on the stamp/visa dates matching the valid period of the passport. DO NOT classify a TRV sticker inside a passport as a Visitor Record.
               *CRITICAL MERGE RULE 2 (ID/License)*: For ID cards, Driver's Licences, and PR Cards, the page containing the primary bio-data (face photo, name, DOB) MUST be ordered as Page 1 (Front), and the backside as Page 2.
               *CRITICAL MERGE RULE 3 (Digital Photo)*: If you see a studio receipt/timestamp page along with a face photo, merge them into ONE single Digital Photo document.
               *CRITICAL MERGE RULE 4*: Merge ALL BANK STATEMENTS, PAYSTUBS, or UTILITY BILLS for the SAME client into a single group.
            3. ROTATION CORRECTION (CRITICAL - TEXT UPRIGHT CHECK): 
               - Look strictly at the MAIN English text/numbers (e.g., 'Canada', 'DRIVER'S LICENCE', 'KIM MIN') and face photo.
               - SPECIAL RULE FOR BC DRIVER'S LICENCES: BC Licences have large text 'DRIVER'S LICENCE BRITISH COLUMBIA' running vertically along the right edge BY DESIGN. IGNORE this vertical side-text! Instead, look at the face photo and the horizontal text 'Canada', 'KIM MIN', 'DOB'. If the face photo is upright and 'KIM MIN' reads left-to-right, IT IS UPRIGHT (0 degrees)!
               - Analyze step-by-step:
                 1) Is the main body text (Name, DOB, Address) reading normally Left-to-Right? -> Output 0
                 2) Is the main body text reading Bottom-to-Top (running vertically pointing left)? -> Output 90
                 3) Is the main body text reading Top-to-Bottom (running vertically pointing right)? -> Output 270
                 4) Is the main body text upside down? -> Output 180
               *Write your physical observation in `rotation_reasoning` first.*
            4. For EACH grouped document, generate an EXACT filename using our strict CRM manual rules provided below.

            [STRICT CRM MANUAL FILENAME RULES]
            Rule 1 (Name): Korean client -> Full Korean Name without spaces (e.g. 홍길동). Foreign client -> VERY FIRST WORD of English Given Name in Title Case (e.g. Richard, Pham).
            {missing_name_rule}
            Rule 2 (Dates): MUST be YYYY.MM.DD (e.g. 2022.01.02). Use dots '.' as delimiters.
            Rule 3 (Delimiter): Underscore '_' between Name, Document Category, and Date/Company.
            Rule 4 (Date Range): Use hyphen '-' for ranges (e.g. 2022.04.22-2022.05.22).
            Rule 5 (Capitalization): Every English word MUST be Title Case (Capitalize First Letter).

            [CATEGORIES & CMS SUFFIX RULES]
            1. Passport (including stamp/visa pages): {{Name}}_PP_{{ExpiryDate YYYY.MM.DD}}
            2. Work Permit / Study Permit / Visitor Record (IMM 1442) / Coop / PGWP / BOWP: {{Name}}_{{WP/SP/VR/Coop/PGWP/BOWP}}_{{ExpiryDate YYYY.MM.DD}}
               (CRITICAL: ONLY the actual permit document itself (IMM 1442 with 'Work Permit' / 'Study Permit' title and permit number). IRCC LETTERS that merely talk about a permit are NOT permits — see rule 26.)
            3. Questionnaire (CanNest Q&A / 질문지): {{Name}}_QA_{{Code}}_{{ReceivedDate YYYY.MM.DD}}
               {{Code}} MUST be EXACTLY one of these short codes — never a description:
                 - Work Permit questionnaire (initial, extension, LMIA, PGWP — any work permit) -> WP
                 - Open Work Permit questionnaire (title says 'OWP' / 'Open Work Permit') -> OWP
                 - Working Holiday (IEC) questionnaire -> WH
                 - Study Permit questionnaire (initial or extension) -> SP
                 - Visitor Record questionnaire (visitor extension) -> VR
                 - Temporary Resident Visa (visitor visa) questionnaire -> TRV
                 - Express Entry questionnaire -> EE
                 - EEBC questionnaire -> EEBC
                 - BC PNP questionnaire -> BCPNP
               NEVER write words like 'Work Permit', 'Extension', 'Initial', 'Renewal', 'Application' in the code.
               e.g. 홍길동_QA_WP_2025.01.14, Richard_QA_SP_2024.11.02, 김철수_QA_EEBC_2025.03.01
            4. Police Certificate: {{Name}}_Police Cert_{{CountryInEnglish}}
            5. Letter of Employment / Confirmation of Employment: {{Name}}_LOE_{{CompanyInEnglish}} (CRITICAL: MUST use 'LOE', NEVER 'Employment Letter'. ONLY for documents certifying past/current employment, usually 1 signature.)
            6. Job Offer / Employment Agreement: {{Name}}_Job Offer_{{CompanyInEnglish}} (CRITICAL: Outlines future terms, usually has BOTH employer and employee signatures.)
            7. Paystub: {{Name}}_Paystub_{{CompanyInEnglish}}_{{StartDate-EndDate}}
            8. Education Certificate / WES: {{Name}}_{{Diploma/Bachelor/Master/Highschool/Certificate/WES}}_{{SchoolName}}
            9. Certificate of Income / NOA: {{Name}}_COI_{{Year YYYY}}
            10. Official English Score: {{Name}}_{{IELTS/CELPIP}}_{{Date YYYY.MM.DD}}
            11. Resume: {{Name}}_Resume_{{ReceivedDate YYYY.MM.DD}} (Keep original .doc/.docx format if uploaded)
            12. Medical Exam / Emedical: {{Name}}_Emedical_{{Year YYYY}}
            13. Marriage Certificate: {{Name}}_Marriage Cert_{{IssueDate YYYY.MM.DD}}
            14. Transcript: {{Name}}_Transcript_{{SchoolName}}
            15. Bank Statement: {{Name}}_Bank Statement_{{Year YYYY}}
            16. Family Certificate: {{Name}}_Family Cert_{{IssueDate YYYY.MM.DD}}
            17. Basic Certificate: {{Name}}_Basic Cert
            18. Birth Certificate: {{Name}}_Birth Cert
            19. Travel Consent: {{ChildName}}_Travel Consent
            20. Provincial ID / ECE Licence: {{Name}}_{{ID/ECE Licence}}_{{ExpiryDate YYYY.MM.DD}}
            21. Driver's Licence: {{Name}}_Driver's Licence_{{ExpiryDate YYYY.MM.DD}} (Use 'Licence', not 'License')
            22. Permanent Resident Card: {{Name}}_PR Card_{{ExpiryDate YYYY.MM.DD}}
            23. Digital Photo / Passport Photo: {{Name}}_Digital Photo (Use .pdf if multiple pages, else .jpg)
            24. T4 (Statement of Remuneration Paid): {{Name}}_T4_{{EmployerNameInEnglish}}_{{Year YYYY}}
            25. Letter of Acceptance / Official Admission Letter (입학허가서): {{Name}}_LOA_{{SchoolNameInEnglish}} (e.g. 공원준_LOA_Metropolitan Community College)
            26. Submission Confirmation Letter (IRCC IMM 5988 / "This confirms that your application has been received by IRCC" / letter allowing you to keep working or studying until a decision — maintained status letter): {{Name}}_Submission Confirmation Letter (CRITICAL: NEVER name this WP/SP/VR even though it mentions a work permit and an "until" date.)

            [CRITICAL FALLBACK RULE FOR UNKNOWN DOCUMENTS]
            - Step 1: If a document does NOT match any categories above, extract the official document title printed at the top of the document (in English, Title Case) and format as: {{Name}}_{{DocumentTitleInEnglish}}.
            - Step 2: If the document title/type is completely ambiguous, set suggested_filename as {{Name}}_Unclassified_확인필요.pdf and set "is_unclassified": true.

            Return ONLY a raw JSON object formatted EXACTLY like this:
            {{
              "page_details": [
                {{
                  "page_index": 1,
                  "rotation_reasoning": "Main body text 'KIM MIN' reads horizontally Left-to-Right. Ignoring BC license vertical side-text. It is upright.",
                  "rotation_needed_clockwise": 0
                }}
              ],
              "documents": [
                {{
                  "client_name": "...",
                  "doc_category": "...",
                  "suggested_filename": "...",
                  "page_indices": [1, 2],
                  "is_unclassified": false,
                  "is_resume": false
                }}
              ]
            }}
            """

      contents = [prompt]
      for p in global_pages:
        contents.append(f"--- Page {p['global_idx']} ---")
        contents.append(
            {"mime_type": "image/jpeg", "data": p["preview_bytes"]}
        )

      try:
        _t0 = time.time()
        response = safe_generate_content(contents, thinking=CRM_THINKING_LEVEL)
        del contents  # [수정] AI에 보낸 미리보기 묶음은 더 필요 없음 → 바로 정리
        st.session_state["crm_ai_seconds"] = round(time.time() - _t0, 1)
        clean_text = (
            response.text.strip().replace("```json", "").replace("```", "")
        )
        data = json.loads(clean_text)

        page_details = data.get("page_details", [])
        rotations = {
            str(item.get("page_index")): item.get(
                "rotation_needed_clockwise", 0
            )
            for item in page_details
        }

        raw_docs_info = data.get("documents", [])

        docs_info = []
        for d in raw_docs_info:
          d["suggested_filename"] = normalize_qa_filename(d.get("suggested_filename", ""))
          if crm_default_name:
            d["suggested_filename"] = replace_unknown_name(d["suggested_filename"], crm_default_name)
          c_name = d.get("client_name", "").strip()
          c_cat = d.get("doc_category", "").strip()

          existing = None
          for item in docs_info:
            name1 = (
                item.get("suggested_filename", "")
                .replace(".pdf", "")
                .replace(".jpg", "")
                .replace(".docx", "")
                .replace(".doc", "")
                .strip()
            )
            name2 = (
                d.get("suggested_filename", "")
                .replace(".pdf", "")
                .replace(".jpg", "")
                .replace(".docx", "")
                .replace(".doc", "")
                .strip()
            )
            if name1 == name2:
              existing = item
              break
            if (
                c_name
                and c_cat
                and c_name == item.get("client_name", "").strip()
                and c_cat == item.get("doc_category", "").strip()
            ):
              if (
                  "bank statement" in c_cat.lower()
                  or "paystub" in c_cat.lower()
                  or "statement" in c_cat.lower()
              ):
                existing = item
                break

          if existing:
            new_indices = d.get("page_indices", [])
            for ni in new_indices:
              if ni not in existing["page_indices"]:
                existing["page_indices"].append(ni)
          else:
            docs_info.append(d)

        # [수정] AI가 서류 종류를 착각해도 본문 내용으로 한 번 더 확인 (예: IMM 5988 접수 확인 레터 → WP로 잘못 지음)
        for d in docs_info:
          d["suggested_filename"] = fix_filename_by_content(
              d.get("suggested_filename", ""), crm_pages_text(global_pages, d.get("page_indices", [])))

      except Exception as e:
        st.error(f"AI 분석 중 오류가 발생했습니다: {e}")
        docs_info = []
        rotations = {}

      status_text.text(
          "3. 분석된 정보를 바탕으로 최종 서류 결합 및 회전/압축 중입니다..."
      )
      progress_step = 1 / max(len(docs_info), 1)

      failed_docs = []

      for idx, doc_info in enumerate(docs_info):
        indices = doc_info.get("page_indices", [])
        if not indices:
          continue

        final_name = doc_info.get("suggested_filename", f"Document_{idx+1}")
        is_unclassified = (
            doc_info.get("is_unclassified", False)
            or "확인필요" in final_name
        )
        is_resume = (
            doc_info.get("is_resume", False)
            or "resume" in final_name.lower()
        )

        source_names = []
        group_pages = []
        for p_idx in indices:
          p_data = next(
              (p for p in global_pages if p["global_idx"] == p_idx), None
          )
          if p_data:
            group_pages.append(p_data)
            if p_data["original_name"] not in source_names:
              source_names.append(p_data["original_name"])

        unique_src_files = list(set([p["original_name"] for p in group_pages]))
        is_all_from_same_pdf = (
            len(unique_src_files) == 1
            and "pdf" in group_pages[0]["mime_type"].lower()
        )
        is_all_from_same_word = (
            len(unique_src_files) == 1 and group_pages[0]["is_word"]
        )
        needs_rotation = any(
            int(rotations.get(str(p["global_idx"]), 0)) != 0
            for p in group_pages
        )

        if is_resume and is_all_from_same_word:
          base_name, _ = os.path.splitext(final_name)
          orig_ext = os.path.splitext(group_pages[0]["original_name"])[1]
          final_name = base_name + orig_ext

          comp_bytes = group_pages[0].get("word_orig_bytes", group_pages[0]["file_bytes"])
          out_mime = group_pages[0].get("word_orig_mime", group_pages[0]["mime_type"])
          orig_kb = len(comp_bytes) / 1024
          comp_kb = orig_kb

          src_display = ", ".join(source_names)
          if len(src_display) > 30:
            src_display = src_display[:27] + "..."

          results.append({
              "original_name": f"분석결과 ({src_display})",
              "suggested_filename": final_name,
              "category": doc_info.get("doc_category", "기타"),
              "client_name": doc_info.get("client_name", ""),
              "mime": out_mime,
              "orig_kb": orig_kb,
              "comp_kb": comp_kb,
              "bytes": comp_bytes,
              "is_unclassified": is_unclassified,
          })
          progress_bar.progress(min((idx + 1) * progress_step, 1.0))
          continue

        if not (
            final_name.lower().endswith(".pdf")
            or final_name.lower().endswith(".jpg")
            or final_name.lower().endswith(".jpeg")
            or final_name.lower().endswith(".doc")
            or final_name.lower().endswith(".docx")
        ):
          if "photo" in final_name.lower() and len(indices) == 1:
            final_name += ".jpg"
          else:
            final_name += ".pdf"

        try:
          if is_all_from_same_pdf:
            src_doc = fitz.open(
                stream=group_pages[0]["file_bytes"], filetype="pdf"
            )
            pdf_indices = [p["pdf_page_idx"] for p in group_pages]

            if (
                len(pdf_indices) == len(src_doc)
                and not needs_rotation
                and pdf_indices == list(range(len(src_doc)))
            ):
              merged_pdf_bytes = group_pages[0]["file_bytes"]
              src_doc.close()
              final_processed_bytes = sanitize_and_unlock_pdf(merged_pdf_bytes)
            else:
              new_doc = fitz.open()
              for p_data in group_pages:
                p_idx = p_data["pdf_page_idx"]
                rot = int(rotations.get(str(p_data["global_idx"]), 0))
                
                new_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                if rot != 0:
                  new_doc[-1].set_rotation((new_doc[-1].rotation + rot) % 360)

              merged_pdf_bytes_io = io.BytesIO()
              new_doc.save(merged_pdf_bytes_io, deflate=True)
              new_doc.close()
              src_doc.close()
              merged_pdf_bytes = merged_pdf_bytes_io.getvalue()
              final_processed_bytes = sanitize_and_unlock_pdf(merged_pdf_bytes)

            comp_bytes, out_mime = process_and_compress_file(
                final_processed_bytes,
                "application/pdf",
                final_name,
                already_sanitized=True,
            )

          else:
            new_doc = fitz.open()
            for p_data in group_pages:
              rot = int(rotations.get(str(p_data["global_idx"]), 0))

              if p_data.get("is_word") and "pdf" not in p_data["mime_type"].lower():
                pdf_page = new_doc.new_page(width=595, height=842)
                w_text = p_data.get("word_text", "")
                pdf_page.insert_text(
                    (50, 50),
                    w_text[:3000]
                    if w_text
                    else f"Word Document: {p_data['original_name']}",
                    fontsize=10,
                )
              elif "pdf" in p_data["mime_type"].lower():
                src_doc = fitz.open(
                    stream=p_data["file_bytes"], filetype="pdf"
                )
                p_idx = p_data["pdf_page_idx"]
                new_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                if rot != 0:
                  new_doc[-1].set_rotation((new_doc[-1].rotation + rot) % 360)
                src_doc.close()
              else:
                # [수정] 사진을 원본 크기(최대 8000px)로 PDF에 넣던 것을 긴 변 2400px로 줄여서 넣음.
                # 페이지 크기도 150dpi 기준으로 → 뒤의 압축 단계에서 사진이 다시 커지지(확대되지) 않음
                img = open_image_small(p_data["file_bytes"], 2400)

                if rot != 0:
                  img = img.rotate(-rot, expand=True)

                img_buf = io.BytesIO()
                img.save(img_buf, format="JPEG", quality=92)
                pdf_page = new_doc.new_page(
                    width=img.width * 72.0 / 150, height=img.height * 72.0 / 150
                )
                pdf_page.insert_image(pdf_page.rect, stream=img_buf.getvalue())
                del img, img_buf

            merged_pdf_bytes_io = io.BytesIO()
            new_doc.save(merged_pdf_bytes_io, deflate=True)
            new_doc.close()
            merged_pdf_bytes = merged_pdf_bytes_io.getvalue()

            is_jpeg = final_name.lower().endswith((".jpg", ".jpeg"))

            if is_jpeg and len(indices) == 1:
              p_data = group_pages[0]
              if "pdf" in p_data["mime_type"].lower():
                src_doc = fitz.open(
                    stream=p_data["file_bytes"], filetype="pdf"
                )
                page = src_doc.load_page(p_data["pdf_page_idx"])
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
                img = Image.frombytes(
                    "RGB", [pix.width, pix.height], pix.samples
                )
                src_doc.close()
              else:
                img = open_image_small(p_data["file_bytes"], 2000)

              try:
                rot = int(rotations.get(str(p_data["global_idx"]), 0))
                if rot != 0:
                  img = img.rotate(-rot, expand=True)
              except Exception:
                pass

              if img.mode != "RGB":
                img = img.convert("RGB")

              img_buf = io.BytesIO()
              img.save(img_buf, format="JPEG", quality=95)
              comp_bytes, out_mime = process_and_compress_file(
                  img_buf.getvalue(),
                  "image/jpeg",
                  final_name,
                  already_sanitized=True,
              )
            else:
              final_processed_bytes = sanitize_and_unlock_pdf(merged_pdf_bytes)
              comp_bytes, out_mime = process_and_compress_file(
                  final_processed_bytes,
                  "application/pdf",
                  final_name,
                  already_sanitized=True,
              )

          orig_kb = sum([len(p["file_bytes"]) for p in group_pages]) / 1024
          comp_kb = len(comp_bytes) / 1024

          src_display = ", ".join(source_names)
          if len(src_display) > 30:
            src_display = src_display[:27] + "..."

          results.append({
              "original_name": f"분석결과 ({src_display})",
              "suggested_filename": final_name,
              "category": doc_info.get("doc_category", "기타"),
              "client_name": doc_info.get("client_name", ""),
              "mime": out_mime,
              "orig_kb": orig_kb,
              "comp_kb": comp_kb,
              "bytes": comp_bytes,
              "is_unclassified": is_unclassified,
          })

        except Exception as e:
          failed_docs.append(final_name)

        progress_bar.progress(min((idx + 1) * progress_step, 1.0))

      if failed_docs:
        status_text.warning(
            "일부 서류 처리에 실패했지만, 나머지 서류의 최적화는"
            " 완료되었습니다."
        )
        st.warning(
            "⚠️ **아래 서류는 파일 손상 또는 변환 중 오류가 발생하여"
            " 제외되었습니다. 원본 파일을 직접 확인해 주세요:**\n\n"
            + "\n".join([f"- {f}" for f in failed_docs])
        )
      else:
        status_text.success(
            "모든 서류의 묶기/분할 및 스마트 회전 최적화가 완료되었습니다."
        )

      for r in results:
        r["final_name"] = ensure_extension(r["suggested_filename"], r["mime"])
      del global_pages
      st.session_state.analysis_results = results
      # [수정] 분석이 끝난 원본 업로드 파일은 서버 메모리에서 비움 (결과 파일은 아래에 그대로 남음)
      # — 원본 + 결과를 둘 다 들고 있어서 직원 여러 명이 쓰면 메모리가 금방 찼음
      st.session_state.uploader_key = str(uuid.uuid4())
      free_memory()
      st.session_state.crm_run_id = str(uuid.uuid4())[:8]  # 새 분석마다 파일명 입력칸 초기화

  if st.session_state.analysis_results:
    st.markdown("---")
    st.subheader("변환 완료된 서류 다운로드")
    if st.session_state.get("crm_ai_seconds") is not None:
      _run = st.session_state.get("gemini_last_run") or {}
      st.caption(f"AI 분석: {_run.get('model', '')} · {st.session_state['crm_ai_seconds']}초")

    results_list = st.session_state.analysis_results
    run_id = st.session_state.get("crm_run_id", "0")

    st.info("✏️ 이름 수정이 필요한 경우, 파일명 칸을 수정한 뒤 **반드시 Enter**를 누르고 다운로드하세요. "
            "(Enter를 누르지 않으면 이전 이름으로 다운로드됩니다)")

    for idx, item in enumerate(results_list):
      col1, col2, col3 = st.columns([3, 3, 2])

      # 파일명 칸 (새 분석마다 칸 초기화 → 이전 분석에서 고친 이름이 섞이지 않음)
      edit_key = f"edit_{run_id}_{idx}"
      if edit_key in st.session_state:
        item["final_name"] = ensure_extension(st.session_state[edit_key], item["mime"])
      is_unknown = bool(UNKNOWN_NAME_RE.match(item["final_name"]))

      with col1:
        st.write(f"**출처**: `{item['original_name']}`")
        st.caption(f"{item['orig_kb']:.1f} KB ➡️ **{item['comp_kb']:.1f} KB**")
        if is_unknown:
          st.warning("⚠️ 이름을 찾지 못했어요. 파일명을 수정한 뒤 Enter를 눌러주세요")
        elif item.get("is_unclassified"):
          st.warning("⚠️ 규칙 미확인 서류 (파일명 수동 확인 필요)")

      with col2:
        st.text_input("파일명", value=item["final_name"], key=edit_key, label_visibility="collapsed")

      with col3:
        safe_download_button(
            "⬇️ 개별 다운로드",
            data=item["bytes"],
            file_name=item["final_name"],
            mime=item["mime"],
            key=f"dl_btn_{run_id}_{idx}_{item['final_name']}",
        )

    # ZIP: 지금 보이는 이름 그대로 (같은 이름은 (2), (3)을 붙여 덮어쓰기 방지)
    zip_buffer = io.BytesIO()
    used = {}
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
      for item in results_list:
        fname = item["final_name"]
        if fname in used:
          used[fname] += 1
          base, ext = os.path.splitext(fname)
          fname = f"{base} ({used[item['final_name']]}){ext}"
        else:
          used[fname] = 1
        zip_file.writestr(fname, item["bytes"])
    zip_buffer.seek(0)

    today_str = datetime.date.today().strftime("%Y%m%d")
    st.markdown("---")
    safe_download_button(
        "📦 전체 서류 ZIP 다운로드",
        data=zip_buffer,
        file_name=f"CRM_Documents_{today_str}.zip",
        mime="application/zip",
        type="primary",
        **_WIDE,
    )

    st.markdown("---")
    if st.button("🔄 전체 리셋", type="secondary", **_WIDE):
      for key in list(st.session_state.keys()):
        if key not in ("password_correct", "app_mode"):  # 로그인·현재 메뉴는 유지
          del st.session_state[key]
      st.session_state.uploader_key = str(uuid.uuid4())
      st.rerun()

# ------------------------------------------
# 메뉴 5: 질문지 기존 정보 기입
# ------------------------------------------
elif app_mode == MENU_5:
    st.title(MENU_5)
    st.caption("기존 손님 서류들과 새 빈 질문지를 올리시면, 알고 있는 정보를 서식 칸에 맞춰 기입해 드립니다.")

    if "menu5_uploader_key" not in st.session_state:
        st.session_state.menu5_uploader_key = str(uuid.uuid4())
    for k in ("qa_rows", "qa_ctx", "qa_sig", "qa_warnings", "qa_base"):
        st.session_state.setdefault(k, None)

    UPLOAD_TYPES = ['pdf', 'docx', 'jpg', 'jpeg', 'png', 'heic', 'heif', 'webp']
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("1. 주 신청자 서류")
        main_files = st.file_uploader(
            "주 신청자의 이전 질문지, 여권, 퍼밋, 이력서 등 (복수 선택)",
            type=UPLOAD_TYPES,
            accept_multiple_files=True,
            key=f"qa_main_files_{st.session_state.menu5_uploader_key}"
        )
    with c2:
        st.subheader("2. 가족 서류 (해당 시)")
        family_files = st.file_uploader(
            "배우자·사실혼 파트너·자녀의 이전 질문지, 여권, 퍼밋, 혼인/가족관계증명서 등",
            type=UPLOAD_TYPES,
            accept_multiple_files=True,
            key=f"qa_family_files_{st.session_state.menu5_uploader_key}",
            help="배우자인지, 사실혼 파트너인지, 자녀인지는 서류와 질문지 내용을 보고 자동으로 구분합니다."
        )
    st.caption("※ 구형 .doc 파일은 Word에서 .docx 또는 PDF로 저장 후 올려주세요.")

    st.subheader("3. 새로 채울 빈 질문지")
    new_q_file = st.file_uploader(
        "채워 넣을 대상 질문지 1부 (입력 칸이 있는 .pdf 또는 .docx)",
        type=['pdf', 'docx'],
        key=f"qa_target_{st.session_state.menu5_uploader_key}"
    )

    # [수정] 파일을 바꾸면 이전 손님의 결과가 남아 잘못 다운로드되는 문제 방지
    current_sig = "|".join([files_signature(main_files or []), files_signature(family_files or []), files_signature([new_q_file])])
    if st.session_state.qa_sig and st.session_state.qa_sig != current_sig:
        st.session_state.qa_rows = None
        st.session_state.qa_ctx = None
        st.session_state.qa_warnings = None
        st.session_state.qa_sig = None

    st.markdown("---")

    def reset_menu5():
        for k in ("qa_rows", "qa_ctx", "qa_sig", "qa_warnings", "qa_base"):
            st.session_state[k] = None
        st.session_state.menu5_uploader_key = str(uuid.uuid4())

    # 결과가 나온 뒤에는 기입 버튼을 회색으로 바꾸고, 아래 다운로드 버튼을 강조
    has_result = bool(st.session_state.qa_rows) and new_q_file is not None
    start_label = "🔁 다시 기입하기" if has_result else "✨ 질문지 정보 기입 시작"
    if st.button(start_label, type="secondary" if has_result else "primary", **_WIDE):
        if not main_files:
            st.warning("1단계: 주 신청자의 서류를 최소 1개 이상 업로드해 주세요.")
        elif not new_q_file:
            st.warning("3단계: 새로 채워야 할 질문지 파일을 업로드해 주세요.")
        elif new_q_file.name.lower().endswith(".docx") and not DOCX_AVAILABLE:
            st.error("서버에 python-docx가 설치되어 있지 않습니다. requirements.txt에 python-docx를 추가해 주세요.")
        else:
            with st.spinner("원본 폼 필드를 분석하여 작성 중입니다. 잠시만 기다려 주세요..."):
                data, warns, ctx = analyze_qa_for_fill(main_files, family_files, new_q_file)
                free_memory()
            st.session_state.qa_warnings = warns
            if data and ctx:
                st.session_state.qa_rows = build_review_rows(data, ctx)
                st.session_state.qa_ctx = ctx
                st.session_state.qa_sig = current_sig
                st.session_state.qa_base = os.path.splitext(new_q_file.name)[0]
                st.rerun()  # 버튼 색 바로 반영

    for w in (st.session_state.qa_warnings or []):
        st.warning(w)

    # 💡 결과 다운로드 (검토 표 없이 바로 — 다운로드한 파일에서 더블체크)
    if st.session_state.qa_rows is not None and new_q_file is not None:
        rows = st.session_state.qa_rows
        if not rows:
            st.info("자료에서 질문지에 기입할 수 있는 정보를 찾지 못했습니다.")
        else:
            for tw in (st.session_state.qa_ctx or {}).get("table_warnings", []) or []:
                st.warning(tw)
            try:
                out_bytes, out_name, out_mime, filled, skipped = build_output_file(
                    rows, st.session_state.qa_ctx, new_q_file.getvalue(), st.session_state.qa_base)
                st.success(f"✅ {filled}개 칸에 기입했습니다. 확인하지 못한 항목은 비워두었으니 손님께 마저 작성해 달라고 요청하세요.")
                run = st.session_state.get("gemini_last_run")
                if run:
                    st.caption(f"AI 분석: {run['model']} · {run['seconds']}초")
                excluded = [r for r in rows if not r.get("기입") and r.get("확인 필요")]
                if excluded or skipped:
                    with st.expander(f"기입하지 않은 항목 {len(excluded) + len(skipped)}개 (값이 칸과 맞지 않거나 위치를 못 찾음)"):
                        for r in excluded:
                            st.write(f"- {r['주변 문구'] or r['칸 (Key)']}: {r['값']}  — {r['확인 필요']}")
                        for k in skipped:
                            st.write(f"- {k}: 서식에서 위치를 찾지 못함")
                safe_download_button(
                    label="📥 Info Filled 질문지 내려받기",
                    data=out_bytes,
                    file_name=out_name,
                    mime=out_mime,
                    type="primary",
                    **_WIDE,
                )
            except Exception as e:
                st.error(f"파일 생성 중 오류가 발생했습니다: {e}")

    # 전체 리셋은 맨 아래
    st.markdown("")
    st.button("🔄 전체 리셋", **_WIDE, on_click=reset_menu5)


# ------------------------------------------
# 메뉴 6: 서류 정보 일치 확인
# ------------------------------------------
elif app_mode == MENU_6:
    st.title(MENU_6)
    st.caption("질문지·이력서·재직/경력증명서·퍼밋·여권 등을 한 번에 올리면, 서류끼리 정보가 맞는지 확인해서 "
               "확인해야 할 내용을 정리해 드립니다. 학생비자 기간 근무시간(Public Policy 적용기간), WP 소지자 학업, "
               "학교(DLI) 변경, 졸업 후 근무 규정도 날짜 기준으로 함께 확인합니다.")
    with st.expander("📏 자동 판정에 쓰는 신분 규정 (날짜 기준)"):
        st.markdown(xc_md_table(["구분", "기간", "기준"], [[r["구분"], r["기간"], r["기준"]] for r in XC_RULES_GUIDE]))
        st.caption("🟦 Public Policy 적용기간 = 해당 기간이라 허용되지만 요건 확인 필요 · ❌ 확인 필요 = 기준 밖 · "
                   "✅ 기준 충족. 공지가 바뀌면 코드의 XC_SP_WORK_RULES 등 표만 고치면 됩니다.")

    if "xc_uploader_key" not in st.session_state:
        st.session_state.xc_uploader_key = str(uuid.uuid4())
    st.session_state.setdefault("xc_result", None)

    xc_files = st.file_uploader(
        "한 손님의 서류 (복수 선택)",
        type=['pdf', 'docx', 'jpg', 'jpeg', 'png', 'heic', 'heif', 'webp'],
        accept_multiple_files=True,
        key=f"xc_files_{st.session_state.xc_uploader_key}",
    )
    st.caption("※ 구형 .doc 파일은 Word에서 .docx 또는 PDF로 저장 후 올려주세요.")

    has_xc = st.session_state.xc_result is not None
    clicked = st.button("🔁 다시 확인하기" if has_xc else "🔍 서류 정보 일치 확인 시작",
                        type="secondary" if has_xc else "primary", **_WIDE)
    # [수정] 결과 화면 전체를 한 칸(placeholder)에 그림 → 다시 확인할 때 통째로 지우고 새로 그림
    # (이전 결과 일부가 남아 카드가 겹쳐 보이고 아래로 스크롤이 안 되던 문제)
    result_area = st.empty()
    if clicked:
        result_area.empty()
        if not xc_files or len(xc_files) < 2:
            st.warning("비교할 서류를 2개 이상 올려주세요.")
        else:
            st.session_state.xc_result = None
            with st.spinner("서류에서 정보를 읽고 서로 비교하는 중입니다..."):
                try:
                    data, warns = xc_run(xc_files)
                    free_memory()
                    if data is None:
                        st.error("읽을 수 있는 서류가 없습니다.")
                    else:
                        alerts, oks, table, rows = xc_analyze(data)
                        client = next((d.get("person_name") for d in data.get("documents") or [] if d.get("person_name")), "")
                        st.session_state.xc_result = {"alerts": alerts, "oks": oks, "table": table, "rows": rows,
                                                      "warns": warns, "client": client}
                        st.session_state.xc_run_id = str(uuid.uuid4())[:8]
                        st.rerun()
                except Exception as e:
                    st.error(f"서류 분석 중 오류가 발생했습니다: {e}")

    res = st.session_state.xc_result
    if res:
      with result_area.container():
        for w in res["warns"]:
            st.warning(w)
        groups = res["alerts"]
        reds = [g for g in groups if g["level"] == "red"]
        yels = [g for g in groups if g["level"] == "yellow"]
        st.markdown("---")
        st.subheader("확인해야 할 내용")
        # [수정] 숫자 카드(metric) 대신 한 줄 글자로 — 가볍고 화면이 겹치지 않음
        st.markdown(f"**🔴 불일치 {len(reds)}건 · 🟡 확인 필요 {len(yels)}건 · ✅ 일치 {len(res['oks'])}건**")
        run = st.session_state.get("gemini_last_run")
        if run:
            st.caption(f"AI 분석: {run['model']} · {run['seconds']}초")

        if not groups:
            st.success("서류끼리 다른 부분을 찾지 못했습니다.")
        for n, g in enumerate(groups, 1):
            icon = "🔴" if g["level"] == "red" else "🟡"
            body = f"#### {icon} {n}. {g['title']}\n\n" + xc_md_table(g["columns"], g["rows"])
            notes_txt = "".join(f"\n> {note}\n" for note in g["notes"])
            checks_txt = ("\n**확인할 것**\n\n" + "\n".join(f"- {c}" for c in g["checks"])) if g["checks"] else ""
            # 카드 하나 = 글 하나 (여러 조각으로 나누지 않아 다시 그릴 때 어긋나지 않음)
            st.markdown(body + notes_txt + checks_txt + "\n\n---")
        if res["oks"]:
            st.success("✅ 일치: " + " · ".join(res["oks"]))

        # [수정] 표 위젯(st.dataframe) 대신 일반 표 — 펼친 칸 높이 계산 오류로 스크롤이 막히는 문제 방지
        with st.expander("📋 근무 이력 서류별 비교표"):
            if res["table"]:
                cols = list(dict.fromkeys(k for r in res["table"] for k in r))
                st.markdown(xc_md_table(cols, [[r.get(c, "") for c in cols] for r in res["table"]]))
            else:
                st.write("근무 이력이 없습니다.")
        with st.expander("📄 서류별로 읽은 정보"):
            if res["rows"]:
                cols = list(res["rows"][0].keys())
                st.markdown(xc_md_table(cols, [[r.get(c, "") for c in cols] for r in res["rows"]]))

        st.markdown("**📝 정리본 (복사해서 CRM·메일에 붙여넣기)**")
        summary = xc_summary_text(res["alerts"], res["oks"], res.get("client", ""))
        try:
            st.code(summary, language=None, wrap_lines=True)  # 긴 줄 자동 줄바꿈
        except TypeError:
            st.code(summary, language=None)
        safe_download_button("📥 정리본 내려받기 (.txt)", data=summary.encode("utf-8"),
                           file_name=f"서류확인_{res.get('client') or 'client'}_{datetime.date.today():%Y%m%d}.txt",
                           mime="text/plain", type="primary", **_WIDE)

    st.markdown("")
    if st.button("🔄 전체 리셋", **_WIDE, key="xc_reset"):
        st.session_state.xc_result = None
        st.session_state.xc_uploader_key = str(uuid.uuid4())
        st.rerun()

# ------------------------------------------
# 메뉴 7: 주정부 이민(PNP) 점수 계산기
# ------------------------------------------
# BC/AB/SK/ON/MB/RCIP 등 주별 배점표로 예상 점수를 계산하는 화면 (AI 호출 없음, 브라우저 안에서만 계산)
elif app_mode == MENU_7:
    import streamlit.components.v1 as components
    st.title(MENU_7)
    st.caption("주를 고르고 항목을 채우면 공식 배점표 기준 예상 점수가 바로 계산됩니다. 각 탭 아래에서 공식 선발 결과 페이지로 이동할 수 있습니다.")
    PNP_CALC_HTML = r'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>캐나다 주정부 이민 점수 계산기</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+KR:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
/* VOICE: 공문서처럼 정확하고 차분한 상담용 도구, 군더더기 없는 실무 톤
   IDEA: 주정부 이민 신청서의 '평가표(assessment grid)' — 항목을 채우면 오른쪽 채점란이 바로 합산됨
   PICTURE: 계산기 자체. 오른쪽에 크게 뜨는 총점 + 기준점 눈금 + 항목별 막대
   COLOUR and TYPE: 흰 종이 + 캐나다 레드 헤더 띠 + 짙은 잉크, IBM Plex Sans KR
   LAYOUT: 레드 띠(제목+주 선택) → 좌측 입력 / 우측 고정 채점표, 600px 이하에선 세로 + 하단 점수 바 */
:root{color-scheme:light dark;
--bg:light-dark(#ffffff,#121316);--ink:light-dark(#17181c,#ecebe8);--mut:light-dark(#5b5f6b,#a3a6ae);
--line:light-dark(#e4e2de,#2c2e33);--soft:light-dark(#f5f4f2,#1b1c20);--red:light-dark(#c8102e,#ff5d6a);
--band:#b50d27;--ok:light-dark(#11734b,#4fd39a);--warn:light-dark(#9a5b00,#f2b54a);--card:light-dark(#ffffff,#18191d)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 "IBM Plex Sans KR","Apple SD Gothic Neo","Noto Sans KR",system-ui,sans-serif;overflow-x:clip}
header{background:var(--band);color:#fff;padding:clamp(24px,4vw,44px) max(5vw,16px) 0}
.hwrap,.main{max-width:1240px;margin:0 auto}
h1{font-size:clamp(28px,4.4vw,44px);line-height:1.1;margin:0 0 8px;font-weight:700;text-wrap:balance;letter-spacing:-.01em}
.lede{margin:0 0 22px;max-width:62ch;opacity:.92;font-size:16px}
.tabs{display:flex;gap:6px;overflow-x:auto;padding-bottom:0;scrollbar-width:thin}
.tabs button{flex:none;font:inherit;font-size:15px;border:0;cursor:pointer;padding:10px 14px 12px;border-radius:10px 10px 0 0;background:rgba(255,255,255,.12);color:#fff;min-height:44px;display:flex;flex-direction:column;align-items:flex-start;line-height:1.2}
.tabs button small{font-size:12px;opacity:.8}
.tabs button:hover{background:rgba(255,255,255,.22)}
.tabs button[aria-selected=true]{background:var(--bg);color:var(--ink)}
.tabs button[aria-selected=true] small{color:var(--mut);opacity:1}
.tabs button.info{background:rgba(0,0,0,.14)}
.tabs button.info[aria-selected=true]{background:var(--bg)}
button:focus-visible,select:focus-visible,input:focus-visible,a:focus-visible{outline:3px solid #ffb703;outline-offset:2px}
.main{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,380px);gap:clamp(20px,3vw,40px);padding:clamp(20px,3vw,36px) max(5vw,16px) 96px}
.phead h2{font-size:24px;line-height:1.2;margin:0 0 4px}
.phead p{margin:0 0 6px;color:var(--mut);font-size:15px}
.meta{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:13px;color:var(--mut);margin:6px 0 4px}
.grp{margin-top:26px;border-top:2px solid var(--ink);padding-top:12px}
.grp h3{margin:0 0 10px;font-size:17px;display:flex;justify-content:space-between;gap:10px}
.grp h3 span{font-weight:500;color:var(--mut);font-size:14px;white-space:nowrap}
.fld{display:grid;grid-template-columns:minmax(0,15em) minmax(0,1fr);gap:6px 16px;align-items:center;padding:9px 0;border-bottom:1px solid var(--line)}
.fld>label,.fld>.lb{font-size:15px;font-weight:500}
.fld .h{grid-column:2;font-size:13px;color:var(--mut);margin-top:-2px}
select,input[type=number]{font:inherit;font-size:16px;width:100%;min-height:44px;padding:8px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)}
select{appearance:none;background-image:linear-gradient(45deg,transparent 50%,var(--mut) 50%),linear-gradient(135deg,var(--mut) 50%,transparent 50%);background-position:calc(100% - 18px) 52%,calc(100% - 13px) 52%;background-size:5px 5px;background-repeat:no-repeat;padding-right:34px}
.numrow{display:flex;gap:10px;align-items:center}.numrow input{max-width:180px}.numrow b{white-space:nowrap;color:var(--red)}
.chk{display:flex;gap:12px;align-items:flex-start;padding:10px 0;border-bottom:1px solid var(--line);cursor:pointer;font-size:15px}
.chk input{width:20px;height:20px;margin:2px 0 0;accent-color:var(--red);flex:none}
.chk span{flex:1}.chk b{white-space:nowrap;font-weight:600;color:var(--mut)}
.chk input:checked~b{color:var(--red)}
[hidden]{display:none!important}
aside{position:sticky;top:16px;align-self:start}
.card{border:1px solid var(--line);border-radius:14px;background:var(--card);padding:22px;box-shadow:0 1px 0 var(--line)}
.card .lab{font-size:14px;color:var(--mut);margin:0}
.big{display:flex;align-items:baseline;gap:8px;margin:2px 0 12px}
.big strong{font-size:clamp(56px,7vw,76px);line-height:1;font-weight:700;color:var(--red);font-variant-numeric:tabular-nums;transition:color .2s}
.big span{font-size:20px;color:var(--mut);white-space:nowrap}
.meter{position:relative;height:12px;border-radius:6px;background:var(--soft);overflow:visible;margin:0 0 6px}
.meter i{position:absolute;left:0;top:0;bottom:0;border-radius:6px;background:var(--red);transition:width .35s ease}
.meter em{position:absolute;top:-5px;bottom:-5px;width:2px;background:var(--ink)}
.mlab{display:flex;justify-content:space-between;font-size:12px;color:var(--mut);margin-bottom:14px}
.pill{display:inline-block;font-size:13px;font-weight:600;padding:4px 10px;border-radius:99px;margin-bottom:14px}
.pill.ok{background:color-mix(in srgb,var(--ok) 14%,transparent);color:var(--ok)}
.pill.no{background:color-mix(in srgb,var(--warn) 16%,transparent);color:var(--warn)}
.pill.na{background:var(--soft);color:var(--mut)}
.rows{display:grid;gap:9px;margin:4px 0 14px}
.row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:2px 10px;font-size:14px}
.row b{font-variant-numeric:tabular-nums;white-space:nowrap;font-weight:600;text-align:right}
.row .bar{grid-column:1/-1;height:5px;border-radius:3px;background:var(--soft);position:relative}
.row .bar i{position:absolute;left:0;top:0;bottom:0;border-radius:3px;background:var(--ink);opacity:.75;transition:width .35s}
.row.neg b{color:var(--red)}.row.neg .bar i{background:var(--red)}
.warn{margin:0 0 12px;padding:10px 12px;border-radius:8px;background:color-mix(in srgb,var(--warn) 13%,transparent);color:var(--ink);font-size:14px}
.notes{margin:0;padding-left:18px;font-size:13px;color:var(--mut)}.notes li{margin:4px 0}
.acts{display:flex;gap:8px;margin-top:16px;flex-wrap:wrap}
.btn{font:inherit;font-size:15px;min-height:44px;padding:8px 16px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
.btn.pri{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.src{margin-top:14px;font-size:13px;color:var(--mut)}.src a{color:var(--ink)}
.infosec{max-width:70ch}.infosec h3{margin:24px 0 6px;font-size:17px}
.draw{margin-top:28px;padding:18px 20px;border-radius:12px;background:var(--soft);border-left:4px solid var(--red)}.draw h3{margin:0 0 4px;font-size:17px}.draw p{margin:0 0 12px;font-size:14px;color:var(--mut)}.dl{display:inline-flex;align-items:center;min-height:44px;padding:8px 16px;border-radius:8px;background:var(--ink);color:var(--bg);text-decoration:none;font-weight:600;font-size:15px}.dl:hover{opacity:.88}
.sub{margin:6px 0 16px;padding:14px 0 0;border-top:1px dashed var(--line)}.subh{display:flex;justify-content:space-between;gap:10px;font-size:15px;font-weight:600;margin-bottom:8px}.subh b{color:var(--red);white-space:nowrap;font-variant-numeric:tabular-nums}.meter.sm{height:8px;margin-bottom:12px}.sub .pill{margin-bottom:10px}
.disc{max-width:1240px;margin:0 auto;padding:0 max(5vw,16px) 40px;font-size:13px;color:var(--mut)}
.dock{display:none}
@media(max-width:900px){.main{grid-template-columns:minmax(0,1fr)}aside{position:static}}
@media(max-width:600px){.fld{grid-template-columns:minmax(0,1fr)}.fld .h{grid-column:1}
.dock{display:flex;position:fixed;left:0;right:0;bottom:0;z-index:5;background:var(--band);color:#fff;padding:10px 16px calc(10px + env(safe-area-inset-bottom));justify-content:space-between;align-items:center;border:0;font:inherit;width:100%;cursor:pointer}
.dock strong{font-size:24px}.dock small{opacity:.85}}
@media(prefers-reduced-motion:reduce){*{transition:none!important}}
</style>
</head>
<body>
<header><div class="hwrap">
<h1>캐나다 주정부 이민(PNP) 점수 계산기</h1>
<p class="lede">퀘벡을 제외한 모든 주·준주와 연방 RCIP 커뮤니티를 한곳에 모았습니다. 주를 고르고 항목을 채우면 오른쪽 채점표가 공식 배점표에 따라 바로 합산됩니다.</p>
<nav class="tabs" id="tabs" role="tablist" aria-label="주 선택"></nav>
</div></header>
<main class="main" id="main"></main>
<p class="disc">이 계산기는 각 주정부가 공개한 배점표(2026년 11월 확인)를 바탕으로 한 예상 점수입니다. 실제 점수는 주정부가 서류를 심사한 뒤 확정하며, 배점표와 선발 기준은 예고 없이 바뀔 수 있습니다. 신청 전에는 반드시 공식 가이드를 확인하세요.</p>
<button class="dock" id="dock" type="button" aria-label="채점표로 이동"><small id="dockName"></small><span><strong id="dockScore">0</strong> <small id="dockMax"></small></span></button>
<script>
{
const S=(v,i)=>v[i]||0;
const pt=(x,v)=>typeof x==='function'?x(v):x;
const wageBC=w=>{w=parseFloat(w);if(!(w>=16))return 0;return Math.min(55,Math.floor(w)-15)};
const wageON=w=>{w=parseFloat(w);if(!(w>0))return 0;return w>=40?15:w>=35?12:w>=30?10:w>=25?8:w>=20?5:0};
const clb4=(ks,lab)=>ks.map((k,i)=>({id:k,t:'sel',l:['읽기','쓰기','듣기','말하기'][i],o:lab}));
const mbLang=[[25,'CLB 8 이상'],[22,'CLB 7'],[20,'CLB 6'],[17,'CLB 5'],[12,'CLB 4'],[0,'CLB 3 이하']];

const N0=[0,'우선 직종 목록에 없음'];
const RC=[
{n:'노스베이 (North Bay & Area, ON)',short:'North Bay',entry:50,st:'2026 접수 중 (월별 인테이크)',cut:'최근 선발 약 91점',url:'https://nbrcip.ca',grid:'https://nbrcip.ca/wp-content/uploads/North-Bay-Area-RCIP-Community-Scoring-Grid-2026.pdf',
 sec:[[15,'비즈니스·금융·행정'],[15,'자연·응용과학'],[15,'보건'],[15,'교육·법·사회·정부 서비스'],[15,'판매·서비스'],[15,'트레이드·운송·장비']],
 occ:[N0,[10,'11100 회계사·감사'],[10,'11102 재무 상담사'],[10,'12200 회계 기술자·부기'],[10,'13110 행정 보조'],[10,'14400 출하·입고 담당'],[10,'21232 소프트웨어 개발자'],[10,'21300 토목 엔지니어'],[10,'21310 전기·전자 엔지니어'],[10,'22220 네트워크·웹 기술자'],[10,'31301 정규 간호사 (RN)'],[10,'32101 실무 간호사 (LPN)'],[10,'33100 치과 보조'],[10,'33102 간호 보조·PSW'],[10,'33103 약국 보조'],[10,'42201 사회·지역 서비스 종사자'],[10,'42202 유아교육 (ECE)'],[10,'44101 재가 돌봄·케어기버'],[10,'64410 경비원 (5% 제한)'],[10,'72100 기계공'],[10,'72106 용접공'],[10,'72200 전기기사'],[10,'72404 항공기 정비사'],[10,'72410 자동차 정비사'],[10,'75110 건설 보조·노무'],[10,'94110 생산 라인 근로자']],
 note:'패스트푸드·소매(편의점·주유소 포함) 직종은 제외'},
{n:'서드베리 (Greater Sudbury, ON)',short:'Sudbury',entry:79,st:'2026 접수 마감',cut:'최근 선발 90점 (2026년 8월), 2026 최저 87점',url:'https://investsudbury.ca/why-sudbury/newcomers/rcipfcip/',
 sec:[[15,'보건'],[15,'천연자원·농업'],[15,'트레이드·운송'],[10,'비즈니스·금융·행정'],[10,'교육·사회·정부 서비스'],[10,'자연·응용과학']],
 occ:[N0,[12,'42202 등록 유아교육 교사 (RECE)'],[10,'21330 광산 엔지니어'],[10,'22100 화학 기술자'],[10,'22300 토목 기술자'],[10,'22301 기계 기술자'],[10,'22303 건설 견적사'],[10,'22310 전기·전자 기술자'],[10,'31102 가정의'],[10,'31301 정규 간호사 (RN)'],[10,'32101 실무 간호사 (RPN)'],[10,'42201 사회·지역 서비스 종사자'],[10,'42203 장애인 강사'],[10,'72106 용접공'],[10,'72400 밀라이트·산업 정비'],[10,'72401 중장비 정비사'],[10,'72410 자동차 정비사'],[10,'73400 중장비 운전'],[8,'32109 재활 보조'],[8,'70010 건설 관리자'],[8,'72411 차체·도장 기술자'],[5,'75110 건설 보조·노무'],[2,'73300 트럭 운전'],[2,'74203 자동차·트럭 부품 설치'],[2,'95100 금속 가공 노무'],[0,'33100·33101·33102·44101 (0점 직종)']]},
{n:'팀민스 (Timmins, ON)',short:'Timmins',entry:79,st:'2026 접수 마감',cut:'2026년 7월 30일부터 79점 미만은 풀 미진입',url:'https://timminsedc.com/immigration/',grid:'https://timminsedc.com/wp-content/uploads/2026/06/Community-Scoring-Grid-RCIP-2026-EN-2.pdf',
 sec:[[15,'트레이드·운송'],[15,'천연자원·농업'],[15,'제조·유틸리티'],[10,'보건'],[10,'교육·사회·정부 서비스']],
 occ:[N0,[10,'31301 정규 간호사 (RN)'],[10,'32101 실무 간호사 (LPN)'],[10,'72401 중장비 정비사'],[10,'73400 중장비 운전'],[8,'21330 광산 엔지니어'],[8,'32104 수의 기술자'],[8,'42201 사회·지역 서비스 종사자'],[8,'42202 유아교육 (ECE)'],[8,'44101 재가 돌봄·케어기버'],[8,'72100 기계공'],[8,'72200 전기기사'],[8,'72410 자동차 정비사'],[7,'33102 간호 보조·PSW'],[7,'72106 용접공'],[7,'72400 밀라이트·산업 정비'],[5,'12200 회계 기술자 (회계 학위 필요)'],[5,'22101 지질·광물 기술자'],[5,'33101 의료 검사 보조'],[5,'73300 트럭 운전'],[5,'74200 철도 야드·선로 정비'],[5,'74203 자동차·트럭 부품 설치'],[5,'75110 건설 보조·노무'],[5,'84100 지하 광산 지원'],[5,'85103 묘목·온실 노무'],[5,'95103 목재·펄프 가공 노무']]},
{n:'선더베이 (Thunder Bay, ON)',short:'Thunder Bay',entry:50,st:'2026 접수 마감',cut:'2026년 8월까지 추천자 평균 89.3점 (최고 116점)',url:'https://gotothunderbay.ca/rural-community-immigration-pilot-rcip/',grid:'https://gotothunderbay.ca/wp-content/uploads/2026/03/Scoring-Grid-Thunder-Bay-2026.pdf',
 sec:[[15,'보건'],[14,'교육·법·사회·정부 서비스'],[13,'트레이드·운송'],[12,'제조·유틸리티'],[11,'판매·서비스'],[10,'비즈니스·금융·행정']],
 occ:[N0,[10,'11202 광고·마케팅·PR 전문가'],[8,'31301 정규 간호사 (RN)'],[8,'33103 약국 보조'],[8,'42201 사회·지역 서비스 종사자'],[8,'44101 재가 돌봄·케어기버'],[8,'72400 밀라이트·산업 정비'],[8,'72410 자동차 정비사'],[6,'13102 급여 담당'],[6,'13110 행정 보조'],[6,'32101 실무 간호사 (LPN)'],[6,'33100 치과 보조'],[6,'33102 간호 보조·PSW'],[6,'62029 경비 감독'],[6,'63200 요리사 (풀서비스 1명)'],[6,'73201 건물 유지보수'],[6,'73300 트럭 운전 (단거리)'],[4,'14100 일반 사무'],[4,'14400 출하·입고 담당'],[4,'42202 유아교육 (ECE)'],[4,'63202 제빵사'],[4,'64100 소매 판매원 (2026 한도 소진)'],[4,'64314 호텔 프런트'],[4,'64410 경비원'],[4,'75110 건설 보조·노무'],[4,'94120 제재소 기계 운전']]},
{n:'픽토 카운티 (Pictou County, NS)',short:'Pictou County',entry:50,st:'2026 접수 마감',cut:'월 약 7명 추천',url:'https://pcrcip.ca',grid:'https://pcrcip.ca/wp-content/uploads/Scoring-Grids-for-EDOs-2026_PCP.pdf',
 sec:[[15,'비즈니스·금융·행정'],[15,'보건'],[15,'교육·법·사회·정부 서비스'],[15,'판매·서비스'],[15,'트레이드·운송'],[15,'제조·유틸리티']],
 occ:[N0,[10,'21211 데이터 사이언티스트'],[10,'21220 사이버보안 전문가'],[10,'21301 기계 엔지니어'],[10,'31120 약사'],[5,'22212 제도 기술자'],[5,'22301 기계 기술자'],[5,'42202 유아교육 (ECE)'],[5,'72100 기계공'],[5,'72310 목수'],[5,'72400 밀라이트·산업 정비'],[5,'72402 HVAC·냉동 정비'],[5,'72410 자동차 정비사'],[5,'72411 차체·도장 기술자'],[5,'73102 석고·드라이월'],[5,'92014 임산물 가공 감독'],[5,'94132 산업용 재봉'],[5,'94152 제본·마감 기계'],[5,'94201 전자 조립·검사'],[5,'94211 목제품 조립·검사'],[3,'12200 회계 기술자·부기'],[2,'33103 약국 보조'],[2,'60020 소매·도매 관리자'],[2,'63200 요리사'],[2,'63202 제빵사'],[2,'75101 자재 운반']]},
{n:'웨스트 쿠트니 (West Kootenay, BC)',short:'West Kootenay',entry:50,st:'2026 접수 마감',cut:'최근 선발 약 93점',url:'https://westkootenayimmigration.ca',grid:'https://westkootenayimmigration.ca/wp-content/uploads/2026/02/West-Kootenay-RCIP-Scoring-Grid-2026.pdf',
 sec:[[20,'보건'],[20,'교육·사회·정부 서비스'],[20,'트레이드·운송'],[15,'비즈니스·금융·행정'],[15,'제조·유틸리티'],[10,'판매·서비스']],
 occ:[N0,[10,'11100 회계사'],[5,'12200 회계 기술자·부기'],[5,'13110 행정 보조'],[5,'31301 정규 간호사 (RN)'],[5,'32101 실무 간호사 (LPN)'],[5,'33102 간호 보조·PSW'],[5,'42201 사회·지역 서비스 종사자'],[5,'42202 유아교육 (ECE)'],[5,'60020 소매·도매 관리자'],[5,'60030 외식업 관리자'],[5,'62200 셰프'],[5,'63100 보험 설계사'],[5,'72400 밀라이트·산업 정비'],[5,'72410 자동차 정비사'],[5,'73300 트럭 운전'],[5,'94140 식음료 가공'],[0,'44101·63200·63202·64314·65200·73112·75101·75110·95109 (0점 직종)']],
 note:'업무의 75% 이상을 West Kootenay 지역에서 수행해야 함'},
{n:'노스 오카나간 슈스왑 (North Okanagan-Shuswap, BC)',short:'North Okanagan-Shuswap',entry:50,st:'2026 접수 마감',cut:'최근 선발 96점 (2026년 9월)',url:'https://rcipnorthokanaganshuswap.com',nos:1,
 secL:'직종 카테고리',sec:[[20,'카테고리 1 (12200·13111·21321·32124·33100·33101·33102·42201·42202)'],[15,'카테고리 2 (14200·63100·72310·72402·72410·73300·90010·94140)'],[10,'카테고리 3 (13100·60030·62010·62021·63202·65310·75110·94212)'],[10,'기타 직종 (secondary NOC)']],
 occL:'시급 가산',occH:'직종별 최저 시급 대비 (모든 직종 최소 $22)',occ:[[0,'최저 기준 시급'],[3,'최저 기준보다 $2 이상'],[5,'최저 기준보다 $5 이상']],
 note:'주유소·패스트푸드·카페테리아 등은 제외, 42201은 고용주당 10명·연 50명 한도'},
{n:'피스 리어드 (Peace Liard, BC)',short:'Peace Liard',entry:50,st:'2026 접수 마감',cut:'2026년 4월 60명, 10월 추가 25명 추천',url:'https://www.nebcimmigration.ca',
 sec:[[12,'보건'],[11,'교육·법·사회·정부 서비스'],[10,'트레이드·운송·장비'],[10,'천연자원·농업'],[9,'비즈니스·금융·행정'],[7,'판매·서비스']],
 occ:[N0,[15,'72404 항공기 정비사'],[15,'72600 조종사·비행 교관'],[13,'33103 약국 보조'],[13,'33109 기타 보건 보조'],[13,'42201 사회·지역 서비스 종사자'],[13,'42202 유아교육 (ECE)'],[10,'12200 회계 기술자·부기'],[10,'13100 행정 담당관'],[10,'13110 행정 보조'],[10,'21222 정보시스템 전문가'],[10,'22220 네트워크·웹 기술자'],[10,'72410 자동차 정비사'],[10,'73201 건물 유지보수'],[10,'73300 트럭 운전 (지역)'],[8,'14401 창고·부품 담당'],[8,'60020 소매·도매 관리자'],[8,'60030 외식업 관리자 (5% 한도)'],[8,'60031 숙박업 관리자'],[8,'63200 요리사'],[3,'14100 일반 사무'],[3,'62010 소매 판매 감독 (5% 한도)'],[3,'62020 외식 감독 (5% 한도)'],[3,'64314 프런트 데스크'],[3,'65100 계산원 (5% 한도)'],[3,'65310 경청소']],
 note:'추천의 최대 20%는 우선 직종 외 직종에 배정 가능 (섹터 점수만)'},
{n:'클레어숄름 (Claresholm, AB)',short:'Claresholm',entry:50,st:'2026 접수 중 (월별 배정)',cut:'2026년 36명 배정',url:'https://claresholm-rcip.ca',
 sec:[[22,'보건'],[17,'제조·유틸리티'],[14,'트레이드·운송'],[13,'교육·법·사회·정부 서비스'],[12,'천연자원·농업'],[10,'판매·서비스 (연 6명 한도)']],
 occ:[N0,[3,'33102 간호 보조'],[3,'72600 비행 교관'],[2,'13100 행정 담당관'],[2,'31301 정규 간호사 (RN)'],[1,'32101 실무 간호사 (LPN)'],[0,'기타 우선 직종 (0점: 목수·조리사·항공 정비 등)']]}
];

const PROV=[
{id:'bc',draw:['BC PNP 초청(ITA) 결과','https://www.welcomebc.ca/immigrate-to-b-c/invitations-to-apply','드로우 날짜·유형·최저 점수·초청 인원'],name:'BC',ko:'브리티시컬럼비아',prog:'BC PNP Skills Immigration – SIRS 등록 점수',max:200,min:null,
 minText:'최소 점수 없음 · 고점자순 초청',date:'프로그램 가이드 2026년 6월판 (2025.12.4 개편 배점)',
 src:[['WelcomeBC Skills Immigration','https://www.welcomebc.ca/immigrate-to-b-c/skills-immigration']],
 groups:[
 ['직접 관련 경력','최대 40',[
  {id:'exp',t:'sel',l:'직접 관련 경력',h:'BC 잡오퍼와 같은 NOC, 최근 10년 이내 유급 경력 (파트타임은 50%)',o:[[20,'5년 이상'],[16,'4년 이상 ~ 5년 미만'],[12,'3년 이상 ~ 4년 미만'],[8,'2년 이상 ~ 3년 미만'],[4,'1년 이상 ~ 2년 미만'],[1,'1년 미만'],[0,'없음']]},
  {id:'canexp',t:'chk',p:10,l:'캐나다 내 직접 관련 경력 1년 이상'},
  {id:'bcemp',t:'chk',p:10,l:'현재 등록 고용주(BC)에서 같은 직종으로 풀타임 근무 중'}]],
 ['학력','최대 40',[
  {id:'edu',t:'sel',l:'최종 학력',o:[[27,'박사'],[22,'석사'],[15,'포스트그래듀에이트 수료증·디플로마'],[15,'학사'],[5,'준학사 (Associate)'],[5,'칼리지 디플로마·수료증 (직업·비직업)'],[0,'고졸 이하']]},
  {id:'eduloc',t:'sel',l:'학위 취득 지역',h:'최종 post-secondary 학위 기준, 하나만 인정',o:[[0,'캐나다 외 / 해당 없음'],[8,'BC주'],[6,'BC 외 캐나다']]},
  {id:'desig',t:'chk',p:5,l:'BC 전문 자격 보유 (SkilledTradesBC 트레이드, 실무간호사·ECE·케어에이드 등 지정 직종)'}]],
 ['언어','최대 40',[
  {id:'lang',t:'sel',l:'영어 또는 불어',h:'4개 영역 중 가장 낮은 CLB 기준',o:[[30,'CLB 9 이상'],[25,'CLB 8'],[20,'CLB 7'],[15,'CLB 6'],[10,'CLB 5'],[5,'CLB 4'],[0,'CLB 4 미만 / 시험 없음']]},
  {id:'bil',t:'chk',p:10,l:'영어·불어 모두 CLB 4 이상 (최근 2년 내 시험)'}]],
 ['잡오퍼 시급','최대 55',[
  {id:'wage',t:'num',l:'BC 잡오퍼 시급 (CAD)',ph:'예: 32.50',h:'$16부터 1달러당 1점, $70 이상 55점. 연봉은 52주와 주당 시간(30~40)으로 나눔',after:v=>wageBC(v.wage)+'점'}]],
 ['근무 지역','최대 25',[
  {id:'area',t:'sel',l:'근무지',d:0,o:[[0,'Area 1: 메트로 밴쿠버'],[5,'Area 2: 스쿼미시·애보츠퍼드·애가시즈·미션·칠리왁'],[15,'Area 3: 그 외 BC 지역']]},
  {id:'regional',t:'chk',p:10,l:'지역 경력(최근 5년 내 Area 2·3에서 1년) 또는 지역 졸업생',show:v=>S(v,'area')>0}]]
 ],
 calc:(v,P,C)=>{const loc=P('edu')>0?P('eduloc'):0;return{secs:[
  ['직접 관련 경력',Math.min(40,P('exp')+C('canexp')+C('bcemp')),40],
  ['학력',Math.min(40,P('edu')+loc+C('desig')),40],
  ['언어',Math.min(40,P('lang')+C('bil')),40],
  ['잡오퍼 시급',wageBC(v.wage),55],
  ['근무 지역',P('area')+(S(v,'area')>0?C('regional'):0),25]],
  notes:['참고: 2026년 10월 29일 Innovate(고경제효과) 드로우 최저 131점 (BC는 직종별 타깃 드로우도 별도 진행)']}}},

{id:'ab',draw:['AAIP 처리 현황 · 드로우 정보','https://www.alberta.ca/aaip-processing-information','스트림별 드로우 날짜·최저 EOI 점수·초청 인원'],name:'AB',ko:'앨버타',prog:'AAIP Worker Expression of Interest',max:100,min:null,
 minText:'최소 점수 없음 · 드로우별 커트라인',date:'Worker EOI Points Grid (2026년 9월 28일자)',
 src:[['AAIP Worker EOI 배점표 (PDF)','https://alberta.ca/system/files/im-worker-stream-expression-of-interest-points-grid.pdf']],
 groups:[
 ['학력','최대 22',[
  {id:'edu',t:'sel',l:'최종 학력',o:[[12,'박사'],[10,'석사'],[7,'학사'],[7,'트레이드 자격증·디플로마'],[4,'칼리지 디플로마·수료증'],[0,'고졸 이하']]},
  {id:'eduloc',t:'sel',l:'캐나다 내 취득 지역',o:[[10,'앨버타주'],[6,'앨버타 외 캐나다'],[0,'캐나다 외 / 해당 없음']]}]],
 ['언어','최대 13',[
  {id:'en',t:'sel',l:'영어 (최저 영역 CLB)',o:[[10,'CLB 6 이상'],[8,'CLB 5'],[5,'CLB 4'],[0,'CLB 3 이하 / 시험 없음']]},
  {id:'fr',t:'sel',l:'불어 (최저 영역 NCLC)',h:'영어·불어 중 높은 쪽 점수 적용, 둘 다 4 이상이면 이중언어 +3',o:[[8,'NCLC 6 이상'],[5,'NCLC 5'],[3,'NCLC 4'],[0,'NCLC 3 이하 / 시험 없음']]}]],
 ['경력','최대 21',[
  {id:'tot',t:'sel',l:'총 경력 (캐나다+해외)',o:[[11,'12개월 이상'],[7,'6~11개월'],[3,'6개월 미만']]},
  {id:'can',t:'sel',l:'캐나다 내 경력',o:[[10,'앨버타 6개월 이상'],[6,'앨버타 외 캐나다 6개월 이상'],[0,'없음']]}]],
 ['나이·가족','최대 13',[
  {id:'age',t:'sel',l:'나이',o:[[3,'18~20세'],[5,'21~34세'],[4,'35~49세'],[3,'50세 이상']]},
  {id:'fam',t:'chk',p:8,l:'앨버타 거주 부모·자녀·형제자매 (시민권자·영주권자, 18세 이상)'}]],
 ['경제적 요소','최대 31',[
  {id:'jo',t:'chk',p:10,l:'앨버타 영구 풀타임 잡오퍼'},
  {id:'sp',t:'sel',l:'지역·특정 산업 잡오퍼',d:0,o:[[0,'해당 없음'],[6,'Rural Renewal 커뮤니티 추천서'],[6,'관광·숙박 협회 회원사 잡오퍼'],[6,'경찰기관(AACP 회원) 잡오퍼']]},
  {id:'loc',t:'sel',l:'잡오퍼 근무지',show:v=>!!v.jo,o:[[0,'캘거리·에드먼턴 CMA'],[5,'Rural Renewal 지정 커뮤니티'],[5,'그 외 앨버타 지역']],d:0},
  {id:'reg',t:'chk',p:10,l:'규제 직종 잡오퍼 + 앨버타 자격·면허 보유'}]]
 ],
 calc:(v,P,C)=>{const en=P('en'),fr=P('fr');return{secs:[
  ['학력',P('edu')+(P('edu')>0?P('eduloc'):0),22],
  ['언어',Math.max(en,fr)+(en>0&&fr>0?3:0),13],
  ['경력',P('tot')+P('can'),21],
  ['나이',P('age'),5],['앨버타 가족',C('fam'),8],
  ['잡오퍼',C('jo')+P('sp'),16],['근무지',v.jo?P('loc'):0,5],['규제 직종',C('reg'),10]],
  warn:en===0&&fr===0?['EOI 제출에는 영어 CLB 4 또는 불어 NCLC 4 이상(4개 영역)이 필요합니다.']:[],
  notes:['참고: 2026년 11월 2일 드로우 최저 51점 (스트림·직종별로 다름)','IRCC 체류 신분, NOC, 고용주 업종은 점수 없이 선발에만 활용']}}},

{id:'sk',draw:['SINP 숙련 근로자 EOI 드로우','https://www.saskatchewan.ca/residents/moving-to-saskatchewan/live-in-saskatchewan/by-immigrating/saskatchewan-immigrant-nominee-program/browse-sinp-programs/applicants-international-skilled-workers/international-skilled-worker-eoi-system','OID·Express Entry 드로우별 최저 점수와 대상 직종'],name:'SK',ko:'서스캐처원',prog:'SINP International Skilled Worker 평가표',max:110,min:60,
 minText:'신청 최소 60점',date:'saskatchewan.ca 배점표 (2026년 확인)',
 src:[['SINP 자격 평가 (공식)','https://www.saskatchewan.ca/residents/moving-to-saskatchewan/live-in-saskatchewan/by-immigrating/saskatchewan-immigrant-nominee-program/assess-your-eligibility']],
 groups:[
 ['신청 카테고리','',[
  {id:'stream',t:'sel',l:'하위 카테고리',np:1,d:0,o:[[0,'Employment Offer (잡오퍼)'],[0,'Occupations In-Demand'],[0,'Saskatchewan Express Entry']]}]],
 ['Factor I · 노동시장 성공 요소','최대 80',[
  {id:'edu',t:'sel',l:'학력',o:[[23,'석사 또는 박사'],[20,'학사 (3년 이상 학위)'],[20,'저니맨 동등 트레이드 자격'],[15,'2~3년 과정 디플로마'],[12,'1년 이상 과정 수료증'],[0,'해당 없음']]},
  {id:'e5',t:'sel',l:'최근 5년 내 숙련 경력',o:[[10,'5년'],[8,'4년'],[6,'3년'],[4,'2년'],[2,'1년'],[0,'없음']]},
  {id:'e10',t:'sel',l:'6~10년 전 숙련 경력',o:[[5,'5년'],[4,'4년'],[3,'3년'],[2,'2년'],[0,'1년 이하 / 없음']]},
  {id:'l1',t:'sel',l:'제1 언어 (영어 또는 불어)',o:[[20,'CLB 8 이상'],[18,'CLB 7'],[16,'CLB 6'],[14,'CLB 5'],[12,'CLB 4'],[0,'시험 없음']]},
  {id:'l2',t:'sel',l:'제2 언어',o:[[10,'CLB 8 이상'],[8,'CLB 7'],[6,'CLB 6'],[4,'CLB 5'],[2,'CLB 4'],[0,'해당 없음']]},
  {id:'age',t:'sel',l:'나이',o:[[0,'18세 미만'],[8,'18~21세'],[12,'22~34세'],[10,'35~45세'],[8,'46~50세'],[0,'50세 초과']]}]],
 ['Factor II · 서스캐처원 연계','최대 30',[
  {id:'offer',t:'chk',p:30,l:'서스캐처원 고용주의 고숙련 잡오퍼',show:v=>S(v,'stream')===0},
  {id:'rel',t:'chk',p:20,l:'서스캐처원 거주 가까운 가족 (시민권자·영주권자)',show:v=>S(v,'stream')>0},
  {id:'work',t:'chk',p:5,l:'최근 5년 내 서스캐처원 12개월 이상 근무 (유효 워크퍼밋)'},
  {id:'study',t:'chk',p:5,l:'서스캐처원 교육기관 1학년 이상 풀타임 수학 (유효 스터디퍼밋)'}]]
 ],
 calc:(v,P,C)=>{const s=S(v,'stream');return{secs:[
  ['학력',P('edu'),23],['숙련 경력',P('e5')+P('e10'),15],['언어',P('l1')+P('l2'),30],['나이',P('age'),12],
  ['서스캐처원 연계',Math.min(30,(s===0?C('offer'):C('rel'))+C('work')+C('study')),30]],
  notes:['60점은 신청 자격일 뿐, 최근 OID·EE 드로우는 대체로 60~75점 선','언어는 최소 CLB 4 필요']}}},

{id:'mb',draw:['MPNP EOI 드로우 결과','https://immigratemanitoba.com/notices/eoi-draw','드로우 회차별 최저 랭킹 점수·초청 인원 (Skilled Worker in Manitoba / Overseas 구분)'],name:'MB',ko:'매니토바',prog:'MPNP EOI 랭킹 점수 + 해외 신청자(SWO) 자격 평가',max:1000,min:null,
 minText:'EOI 최소 점수 없음 · 해외 신청자는 자격 60점 이상',date:'immigratemanitoba.com 배점 (2026년 11월 확인)',
 src:[['Immigrate Manitoba','https://immigratemanitoba.com']],
 groups:[
 ['언어 · 제1 공용어 (영역별)','EOI 125 · SWO 25',[...clb4(['r','w','li','s'],mbLang),
  {id:'l2',t:'chk',p:25,l:'제2 공용어 CLB 5 이상'}]],
 ['나이','EOI 75 · SWO 10',[
  {id:'age',t:'sel',l:'EOI 제출일 기준 나이',o:[[0,'18세 미만'],[20,'18세'],[30,'19세'],[40,'20세'],[75,'21~45세'],[40,'46세'],[30,'47세'],[20,'48세'],[10,'49세'],[0,'50세 이상']]}]],
 ['경력','EOI 175 · SWO 15',[
  {id:'exp',t:'sel',l:'최근 5년 풀타임 경력',h:'주 30시간 이상, 한 고용주에서 6개월 이상',o:[[75,'4년 이상'],[60,'3년'],[50,'2년'],[40,'1년'],[0,'1년 미만']]},
  {id:'lic',t:'chk',p:100,l:'매니토바 면허 직종 — 면허 절차 모두 완료 (EOI만)'}]],
 ['학력','EOI 125 · SWO 25',[
  {id:'edu',t:'sel',l:'최종 학력',o:[[125,'석사 또는 박사'],[115,'2년 이상 과정 2개 이상'],[110,'3년 이상 과정 1개'],[100,'2년 과정 1개'],[70,'1년 과정'],[70,'트레이드 자격증'],[0,'정규 post-secondary 없음']]}]],
 ['적응력','EOI 500 · SWO 25',[
  {id:'dem',t:'sel',l:'매니토바 수요 (Manitoba Demand)',d:0,o:[[0,'해당 없음'],[500,'매니토바 6개월 이상 재직 + 동일 고용주 장기 잡오퍼'],[500,'Strategic Initiative 초청(ITA) 받음']]},
  {id:'conn',t:'sel',l:'매니토바 연고 (가장 높은 1개)',d:0,o:[[0,'없음'],[200,'가까운 친척'],[100,'매니토바 근무 6개월 이상'],[100,'매니토바 post-secondary 2년 이상 이수'],[50,'매니토바 post-secondary 1년 이수'],[50,'친구 또는 먼 친척']]},
  {id:'reg',t:'chk',p:50,l:'위니펙 외 지역 정착 (지역 연고 필요)'}]],
 ['위험 요소','EOI 감점',[
  {id:'wo',t:'chk',p:-100,l:'다른 주에서 근무한 경력'},
  {id:'so',t:'chk',p:-100,l:'다른 주에서 공부한 경력'}]]
 ],
 calc:(v,P,C)=>{const L=['r','w','li','s'].map(P),lang=Math.min(125,L.reduce((a,b)=>a+b,0)+C('l2'));
  const conn=S(v,'conn'),dem=S(v,'dem');
  const sLow=[0,12,17,20,22,25].indexOf(Math.min(...L));const sL1=[0,12,14,16,18,20][sLow<0?0:sLow];
  const sAge=[0,4,6,8,10,8,6,4,2,0][S(v,'age')],sExp=[15,12,10,8,0][S(v,'exp')],sEdu=[25,23,20,20,14,14,0][S(v,'edu')];
  const sAd=Math.max([0,20,12,12,10,10][conn],dem===2?20:0);
  const sReg=sAd>0&&v.reg?5:0;const sTot=sL1+(v.l2?5:0)+sAge+sExp+sEdu+sAd+sReg;
  return{secs:[
  ['언어',lang,125],['나이',P('age'),75],['경력',Math.min(175,P('exp')+C('lic')),175],['학력',P('edu'),125],
  ['적응력',Math.min(500,Math.max(P('dem'),P('conn')+(conn>0?C('reg'):0))),500],['위험 요소 감점',C('wo')+C('so'),0]],
  sub:{t:'해외 신청자(SWO) 자격 평가',total:sTot,max:100,min:60,ok:sAd>0,
   bad:sAd>0?'':'매니토바 연고가 없으면 SWO 신청 불가',
   rows:[['언어',sL1+(v.l2?5:0),25],['나이',sAge,10],['경력',sExp,15],['학력',sEdu,25],['적응력',sAd+sReg,25]]},
  notes:['참고: 2026년 10월 22일 Skilled Worker in Manitoba 드로우 최저 846점','SWO 자격 점수는 같은 입력값을 해외 신청자 100점 평가표로 환산한 값 (언어는 4개 영역 중 최저 CLB 기준)','해외 신청자는 SWO 60점 이상을 충족한 뒤 EOI 랭킹으로 다시 경쟁']}}},

{id:'on',draw:['OINP 초청(ITA) 결과','https://www.ontario.ca/page/invitations-apply-oinp','스트림별 초청 날짜·점수 범위. Workforce Priority 스트림 첫 드로우는 이 페이지에 게시 예정'],name:'ON',ko:'온타리오',prog:'OINP Ontario Workforce Priority Stream EOI',max:132,min:null,
 minText:'최소 점수 없음 · 드로우별 커트라인',date:'ontario.ca 배점 (2026년 10월 20일 업데이트)',
 src:[['OINP (ontario.ca)','https://www.ontario.ca/page/ontario-immigrant-nominee-program-oinp']],
 groups:[
 ['잡오퍼·고용','최대 72',[
  {id:'teer',t:'sel',l:'잡오퍼 NOC TEER',o:[[9,'TEER 0 또는 1'],[6,'TEER 2 또는 3'],[0,'TEER 4 또는 5']]},
  {id:'cat',t:'sel',l:'NOC 대분류 (첫 자리)',o:[[10,'3 · 보건'],[8,'7 · 트레이드·운송·장비'],[6,'2 · 자연·응용과학'],[4,'0 경영 · 1 비즈니스·행정 · 4 교육·법·사회 · 8 천연자원·농업 · 9 제조·유틸리티'],[2,'5 예술·문화·스포츠 · 6 판매·서비스']]},
  {id:'wage',t:'num',l:'잡오퍼 시급 (CAD)',ph:'예: 36.00',h:'$40 이상 15 · $35 12 · $30 10 · $25 8 · $20 5',after:v=>wageON(v.wage)+'점'},
  {id:'pos',t:'sel',l:'잡오퍼 직무에서 온타리오 풀타임 근무',o:[[18,'24개월 초과'],[15,'13~24개월'],[12,'6~12개월'],[0,'6개월 미만 / 해당 직무 미근무']]},
  {id:'onx',t:'sel',l:'온타리오 근무 경력 (직무 무관)',h:'잡오퍼 직무 6개월 미만일 때 대신 적용',show:v=>v.pos===3,o:[[12,'24개월 초과'],[9,'13~24개월'],[6,'6~12개월'],[0,'6개월 미만 / 미근무']]},
  {id:'earn',t:'sel',l:'캐나다 연소득',h:'최근 5년 내 CRA 소득확인서(NOA) 1건 기준',o:[[10,'$80,000 이상'],[8,'$70,000~79,999'],[6,'$50,000~69,999'],[4,'$30,000~49,999'],[0,'$30,000 미만 / 없음']]},
  {id:'status',t:'sel',l:'캐나다 체류 신분',o:[[10,'유효한 워크퍼밋'],[5,'유효한 스터디퍼밋'],[0,'없음']]}]],
 ['학력','최대 20',[
  {id:'edu',t:'sel',l:'최종 학력',h:'캐나다 학위 또는 ECA 필요',o:[[10,'박사 / 의학·치의학·수의학·검안학'],[8,'석사'],[6,'학사 이상 대학 수료증·디플로마'],[6,'학사'],[5,'온타리오 칼리지 대학원 수료증 (OCGC)'],[5,'학사 미만 대학 수료증·디플로마'],[5,'기타 칼리지·CEGEP 수료증·디플로마'],[5,'견습·트레이드 자격'],[0,'칼리지·트레이드 미만']]},
  {id:'cedu',t:'sel',l:'캐나다 post-secondary 학위 수',h:'1년 이상 풀타임 과정',o:[[10,'2개 이상'],[5,'1개'],[0,'없음']]}]],
 ['언어','최대 25',[
  {id:'lang',t:'sel',l:'영어 또는 불어 (최저 영역)',o:[[15,'CLB 9 이상'],[12,'CLB 8'],[8,'CLB 7'],[4,'CLB 6'],[0,'CLB 5 이하']]},
  {id:'nl',t:'sel',l:'공용어 구사 수',o:[[10,'영어·불어 2개 (모두 CLB 6 이상)'],[5,'1개']]}]],
 ['근무 지역','최대 15',[
  {id:'region',t:'sel',l:'잡오퍼 근무지',d:5,o:[[15,'북부 온타리오 (서드버리·선더베이 등)'],[10,'동부 온타리오 (오타와·킹스턴 등)'],[10,'GTA 외 중부 (워털루·궬프·심코 등)'],[10,'남서부 (해밀턴·런던·나이아가라·윈저 등)'],[5,'GTA (토론토 제외: 더럼·할튼·필·요크)'],[0,'토론토']]}]]
 ],
 calc:(v,P)=>({secs:[['NOC TEER',P('teer'),9],['NOC 대분류',P('cat'),10],['시급',wageON(v.wage),15],
  ['온타리오 경력',P('pos')>0?P('pos'):P('onx'),18],['캐나다 소득',P('earn'),10],['체류 신분',P('status'),10],
  ['학력',P('edu')+P('cedu'),20],['언어',P('lang')+P('nl'),25],['근무 지역',P('region'),15]],
  notes:['자영업 의사(self-employed physician) 경로는 시급 항목 없이 최대 117점','2026년 7월 신설 Workforce Priority 스트림 기준 (기존 8개 스트림 대체)']})},

{id:'nbee',draw:['NBPNP 2026년 초청 결과','https://www2.gnb.ca/content/gnb/en/corporate/promo/immigration/immigrating-to-nb/invitations-to-apply/previous-invitations-2026.html','스트림·경로·대상 직종별 초청 인원'],name:'NB EE',ko:'뉴브런즈윅 EE',prog:'NB Express Entry Stream 선발 요소',max:100,min:67,
 minText:'신청 최소 67점',date:'NB Express Entry 가이드 기준',
 src:[['ImmigrationNB (gnb.ca)','https://www.gnb.ca/en/topic/family-home-community/immigration/provincial-nominee-program.html']],
 groups:[
 ['나이','최대 12',[{id:'age',t:'sel',l:'나이',o:[[12,'22~35세'],[11,'36세'],[10,'37세'],[9,'38세'],[8,'39세'],[7,'40세'],[6,'41세'],[5,'42세'],[4,'43세'],[3,'44세'],[2,'45세'],[1,'46세'],[0,'19~21세 / 47~55세']]}]],
 ['공용어 · 제1 공용어 (영역별)','최대 28',[...clb4(['r','w','li','s'],[[6,'CLB 9 이상'],[5,'CLB 8'],[4,'CLB 7'],[0,'CLB 7 미만 (자격 미달)']]),
  {id:'l2',t:'chk',p:4,l:'제2 공용어 CLB 5 이상 (4개 영역)'}]],
 ['학력·경력','최대 40',[
  {id:'edu',t:'sel',l:'최종 학력',o:[[25,'박사'],[23,'석사 / 면허 전문직 학위'],[22,'2개 이상 학위 (1개는 3년 이상)'],[21,'학사 또는 3년 이상 과정'],[19,'2년 과정'],[15,'1년 과정'],[5,'고등학교 졸업']]},
  {id:'exp',t:'sel',l:'TEER 0~3 경력 (최근 10년)',o:[[15,'6년 이상'],[13,'4~5년'],[11,'2~3년'],[9,'1년']]}]],
 ['NB 고용·적응력','최대 20',[
  {id:'emp',t:'chk',p:10,l:'NB에서 근무 중 (LMIA 승인, 또는 LMIA 면제로 지명 고용주에서 1년 이상)'},
  {id:'a1',t:'chk',p:10,l:'NB 풀타임 근무 1년 이상 (TEER 0~3)'},
  {id:'a2',t:'chk',p:5,l:'NB 교육기관 2년 이상 풀타임 수학'},
  {id:'a3',t:'chk',p:5,l:'적격 NB 잡오퍼 보유'},
  {id:'a4',t:'chk',p:5,l:'NB 거주 친척 (12개월 이상, 시민권자·영주권자)'},
  {id:'a5',t:'chk',p:5,l:'배우자 영어·불어 CLB 4 이상'},
  {id:'a6',t:'chk',p:5,l:'배우자 NB 풀타임 근무 1년 이상'},
  {id:'a7',t:'chk',p:5,l:'배우자 NB 2년 이상 풀타임 수학'}]]
 ],
 calc:(v,P,C)=>{const L=['r','w','li','s'].map(P);return{secs:[['나이',P('age'),12],
  ['공용어',L.reduce((a,b)=>a+b,0)+C('l2'),28],['학력',P('edu'),25],['경력',P('exp'),15],['NB 고용',C('emp'),10],
  ['적응력',Math.min(10,['a1','a2','a3','a4','a5','a6','a7'].reduce((a,k)=>a+C(k),0)),10]],
  warn:L.some(x=>x===0)?['제1 공용어는 4개 영역 모두 CLB 7 이상이어야 신청할 수 있습니다.']:[],
  notes:['적응력은 여러 항목을 체크해도 최대 10점','최근 EE 드로우는 Employment in New Brunswick 경로 위주']}}},

{id:'nbsw',draw:['NBPNP 2026년 초청 결과','https://www2.gnb.ca/content/gnb/en/corporate/promo/immigration/immigrating-to-nb/invitations-to-apply/previous-invitations-2026.html','스트림·경로·대상 직종별 초청 인원'],name:'NB SW',ko:'뉴브런즈윅 SW',prog:'NB Skilled Worker Stream 선발 요소',max:100,min:60,
 minText:'신청 최소 60점',date:'NB Skilled Worker 가이드 (2026년)',
 src:[['ImmigrationNB (gnb.ca)','https://www.gnb.ca/en/topic/family-home-community/immigration/provincial-nominee-program.html']],
 groups:[
 ['나이','최대 10',[{id:'age',t:'sel',l:'나이',o:[[10,'22~55세'],[8,'19~21세']]}]],
 ['언어 · 제1 공용어 (영역별)','최대 28',[...clb4(['r','w','li','s'],[[6,'CLB 7 이상'],[5,'CLB 5~6'],[4,'CLB 4'],[0,'CLB 4 미만 (자격 미달)']]),
  {id:'l2',t:'chk',p:4,l:'제2 공용어 CLB 4 이상 (4개 영역)'}]],
 ['학력·경력','최대 40',[
  {id:'edu',t:'sel',l:'최종 학력',o:[[20,'박사'],[20,'석사 / 면허 전문직 학위'],[19,'2개 이상 학위 (1개는 3년 이상)'],[19,'학사 또는 3년 이상 과정'],[18,'2년 과정'],[17,'1년 과정'],[15,'고등학교 졸업']]},
  {id:'exp',t:'sel',l:'최근 5년 내 희망 직종 경력',o:[[20,'5년'],[16,'4년'],[12,'3년'],[8,'2년'],[5,'1년'],[0,'1년 미만']]}]],
 ['적응력','최대 12',[
  {id:'nbw',t:'sel',l:'NB 근무 경력 (최근 5년)',d:0,o:[[0,'없음'],[7,'1년 이상'],[10,'2년 이상']]},
  {id:'nbs',t:'sel',l:'NB post-secondary 수학',d:0,o:[[0,'없음'],[7,'1년 이상'],[10,'2년 이상']]},
  {id:'lmia',t:'chk',p:8,l:'고용주 LMIA 승인 / LMIA 면제 / 주정부 해외 채용 행사로 채용'},
  {id:'grad',t:'chk',p:7,l:'NB post-secondary 졸업 + NB 근무 6개월 이상'},
  {id:'rel',t:'chk',p:5,l:'NB 거주 가까운 친척 (12개월 이상)'},
  {id:'spw',t:'chk',p:5,l:'배우자 NB 근무 1년 이상'},
  {id:'spl',t:'chk',p:5,l:'배우자 CLB 4 이상'}]],
 ['우선 직종','최대 10',[
  {id:'pri',t:'chk',p:10,l:'우선 직종 (교육·보건·제조·운송·비즈니스 서비스센터) + 현지 채용 노력 입증'}]]
 ],
 calc:(v,P,C)=>{const L=['r','w','li','s'].map(P);return{secs:[['나이',P('age'),10],
  ['언어',L.reduce((a,b)=>a+b,0)+C('l2'),28],['학력',P('edu'),20],['경력',P('exp'),20],
  ['적응력',Math.min(12,P('nbw')+P('nbs')+C('lmia')+C('grad')+C('rel')+C('spw')+C('spl')),12],['우선 직종',C('pri'),10]],
  warn:L.some(x=>x===0)?['4개 영역 모두 최소 CLB 4가 필요합니다.']:[],
  notes:['2026년 5월 4일부터 NB Experience 경로 초청은 보건·교육·건설 분야로 제한','적응력은 최대 12점']}}},

{id:'pei',draw:['PEI EOI 드로우 결과','https://www.princeedwardisland.ca/en/information/office-of-immigration/expression-of-interest-draws','월별 초청 인원과 선발 기준 (Labour·EE 최저 점수는 비공개)'],name:'PEI',ko:'프린스에드워드아일랜드',prog:'PEI PNP EOI 배점 (Labour Impact · Express Entry)',max:100,min:null,
 minText:'커트라인 비공개 · 직종·산업 우선 선발',date:'PEI Workforce Application Guide (2026년 1월)',
 src:[['PEI Workforce Application Guide (PDF)','https://www.princeedwardisland.ca/sites/default/files/publications/pei_workforce_application_guide.pdf']],
 groups:[
 ['스트림','',[{id:'stream',t:'sel',l:'신청 스트림',np:1,d:0,o:[[0,'Express Entry · 잡오퍼 있음'],[0,'Express Entry · 잡오퍼 없음'],[0,'Skilled Worker / Critical Worker'],[0,'Intermediate Experience / Occupations in Demand'],[0,'International Graduate']]}]],
 ['나이·언어·학력·경력','',[
  {id:'age',t:'sel',l:'나이',o:[[v=>[7,7,7,7,10][S(v,'stream')],'18~24세'],[v=>[20,20,15,15,25][S(v,'stream')],'25~29세'],[v=>[15,15,15,15,25][S(v,'stream')],'30~44세'],[v=>[10,10,10,10,15][S(v,'stream')],'45~49세'],[0,'50세 이상']]},
  {id:'lang',t:'sel',l:'언어 (최저 영역)',show:v=>S(v,'stream')<4,o:[[v=>S(v,'stream')===2?20:0,'고용주 서명 PEIW-02 (Skilled Worker 한정)'],[20,'CLB 9~10'],[v=>[15,15,17,17][S(v,'stream')],'CLB 8'],[v=>[10,10,15,15][S(v,'stream')],'CLB 7'],[v=>[0,0,10,10][S(v,'stream')],'CLB 6'],[v=>[0,0,5,5][S(v,'stream')],'CLB 5'],[0,'CLB 4 이하']]},
  {id:'edu',t:'sel',l:'최종 학력',o:[[v=>[15,15,15,15,35][S(v,'stream')],'석사 또는 박사'],[v=>[12,12,12,15,20][S(v,'stream')],'학사 (3년 이상)'],[v=>[10,10,10,15,20][S(v,'stream')],'디플로마 (1~2년 이상)'],[0,'고등학교 졸업']]},
  {id:'exp',t:'sel',l:'풀타임 경력',show:v=>S(v,'stream')<4,o:[[v=>[15,20,20,20][S(v,'stream')],'6년 초과'],[15,'4~6년'],[10,'2~4년'],[v=>S(v,'stream')<2?5:0,'1~2년'],[0,'1년 미만']]}]],
 ['고용','',[
  {id:'e1',t:'chk',p:5,l:'워크퍼밋으로 PEI 영구직 근무 중',show:v=>S(v,'stream')!==1},
  {id:'e2',t:'chk',p:v=>S(v,'stream')===0?5:10,l:'학력과 관련된 PEI 잡오퍼',show:v=>S(v,'stream')!==1},
  {id:'e5',t:'chk',p:5,l:'경력과 관련된 PEI 잡오퍼',show:v=>S(v,'stream')>=2},
  {id:'e3',t:'chk',p:5,l:'PEI 규제기관의 해외 자격 인증 (ECA 아님)'},
  {id:'e4',t:'chk',p:5,l:'PEI 1년 이상 연속 풀타임 근무'}]],
 ['적응력','',[
  {id:'f1',t:'chk',p:5,l:'PEI 거주 가까운 가족 (12개월 이상, 시민권자·영주권자)'},
  {id:'f2',t:'chk',p:5,l:'배우자 또는 자녀 CLB 6 이상'},
  {id:'f3',t:'chk',p:5,l:'PEI 주거용 부동산 12개월 이상 소유'},
  {id:'f4',t:'chk',p:5,l:'PEI post-secondary 졸업'},
  {id:'f5',t:'chk',p:5,l:'배우자 최근 5년 내 3년 이상 경력'},
  {id:'f6',t:'chk',p:5,l:'자녀 PEI 교육기관 6개월 이상 재학',show:v=>S(v,'stream')>=2}]]
 ],
 calc:(v,P,C)=>{const s=S(v,'stream'),ig=s===4;
  const mx={age:[20,20,15,15,25][s],lang:ig?0:20,edu:[15,15,15,15,35][s],exp:ig?0:[15,20,20,20][s],emp:[15,10,15,15,20][s],ad:[15,15,15,15,20][s]};
  const emp=(s!==1?C('e1')+C('e2'):0)+(s>=2?C('e5'):0)+C('e3')+C('e4');
  const ad=C('f1')+C('f2')+C('f3')+C('f4')+C('f5')+(s>=2?C('f6'):0);
  const secs=[['나이',P('age'),mx.age]];
  if(!ig){secs.push(['언어',P('lang'),20]);}
  secs.push(['학력',P('edu'),mx.edu]);
  if(!ig){secs.push(['경력',Math.min(mx.exp,P('exp')),mx.exp]);}
  secs.push(['고용',Math.min(mx.emp,emp),mx.emp],['적응력',Math.min(mx.ad,ad),mx.ad]);
  return{secs,notes:['PEI는 최소·커트라인 점수를 공개하지 않으며, 최근 드로우는 우선 직종·산업 중심','가이드 표 일부(고졸 학력 등)는 스트림별 해석이 필요해 보수적으로 계산']}}},

{id:'nt',draw:['NWT 이민 (드로우 결과 공지)','https://www.immigratenwt.ca','드로우 결과는 NWT 정부 보도자료로 점수 범위와 함께 발표'],name:'NWT',ko:'노스웨스트준주',prog:'NTNP Employer-Driven Stream EOI',max:845,min:null,
 minText:'최소 점수 없음 · 드로우별 선발',date:'Employer-Driven Stream EOI 배점표 (2026년 도입)',
 src:[['NWT EOI 배점표 (PDF)','https://www.immigratenwt.ca/sites/immigratenwt/files/employer-driven_stream_expression_of_interest_points_grid.pdf']],
 groups:[
 ['A · 인적 자본 — 언어 (영역별)','최대 125',[...clb4(['r','w','li','s'],[[25,'CLB 8 이상'],[22,'CLB 7'],[20,'CLB 6'],[17,'CLB 5'],[12,'CLB 4'],[0,'CLB 4 미만']]),
  {id:'l2',t:'chk',p:25,l:'제2 공용어 CLB 5 이상'}]],
 ['A · 인적 자본 — 나이·경력·학력','최대 250',[
  {id:'age',t:'sel',l:'나이',o:[[0,'18세 미만'],[40,'18~20세'],[50,'21~44세'],[30,'45~49세'],[10,'50세 이상']]},
  {id:'exp',t:'sel',l:'최근 10년 동일·유사 직종 풀타임 경력',o:[[100,'5년 이상'],[80,'4년'],[60,'3년'],[40,'2년'],[20,'1년'],[10,'6개월'],[0,'6개월 미만']]},
  {id:'edu',t:'sel',l:'학력',o:[[100,'지명 직종과 관련된 post-secondary'],[80,'석사 또는 박사'],[60,'학사'],[50,'트레이드 자격증'],[40,'디플로마'],[20,'post-secondary 수료증'],[0,'정규 post-secondary 없음']]}]],
 ['B · NWT 노동시장 연계','최대 340',[
  {id:'teer',t:'sel',l:'NWT 지명 직종 TEER',o:[[100,'TEER 0 또는 1'],[60,'TEER 2 또는 3'],[30,'TEER 4 또는 5']]},
  {id:'trade',t:'chk',p:40,l:'지정 숙련 트레이드 직종 잡오퍼'},
  {id:'loc',t:'chk',p:50,l:'옐로나이프 외 NWT 지역 풀타임 근무'},
  {id:'nwx',t:'sel',l:'NWT 풀타임 근무 경력 (최근 10년)',o:[[100,'3년 이상'],[75,'2년'],[50,'1년'],[0,'1년 미만']]},
  {id:'wp',t:'chk',p:50,l:'NWT 고용주 지정 워크퍼밋 보유'}]],
 ['C · NWT 적응력','최대 130',[
  {id:'nwe',t:'sel',l:'NWT 교육기관 학력',o:[[100,'디플로마 이상'],[75,'수료증'],[0,'없음']]},
  {id:'fam',t:'chk',p:30,l:'NWT 거주 조부모·부모·형제자매 (시민권자·영주권자)'}]]
 ],
 calc:(v,P,C)=>({secs:[['언어',Math.min(125,P('r')+P('w')+P('li')+P('s')+C('l2')),125],['나이',P('age'),50],['경력',P('exp'),100],['학력',P('edu'),100],
  ['NWT 고용 (TEER)',P('teer'),100],['트레이드 잡오퍼',C('trade'),40],['근무 지역',C('loc'),50],['NWT 경력',P('nwx'),100],['워크퍼밋',C('wp'),50],
  ['NWT 학력',P('nwe'),100],['NWT 가족',C('fam'),30]],notes:['고용주가 EOI를 제출하고 외국인 근로자는 설문을 작성하는 방식','2026년 배정 300명, 연 4회 드로우']})},

{id:'rcip',name:'RCIP',ko:'농촌 커뮤니티 이민',prog:'Rural Community Immigration Pilot — 커뮤니티 추천 점수',max:125,
 min:v=>RC[S(v,'com')].entry,minText:v=>RC[S(v,'com')].entry===79?'풀 진입 최소 79점 · 각 요소 10점 이상':'최소 50점 · 각 요소 10점 이상',
 date:'커뮤니티별 2026년 배점표 (2026년 10~11월 확인)',tag:v=>RC[S(v,'com')].n,
 src:v=>{const c=RC[S(v,'com')];return[[c.short+' 공식 사이트',c.url]].concat(c.grid?[[c.short+' 배점표 (PDF)',c.grid]]:[])},
 draw:v=>{const c=RC[S(v,'com')];return[c.short+' RCIP 인테이크·선발 공지',c.url,`${c.st} · ${c.cut}`]},
 groups:[
 ['커뮤니티','',[{id:'com',t:'sel',l:'추천 커뮤니티',np:1,d:0,reset:['sec','occ'],o:()=>RC.map(c=>[0,c.n]),h:'점수제를 쓰는 9개 커뮤니티. 선착순·체크리스트 방식 5곳은 아래 참고'}]],
 ['① 잡오퍼','최대 25',[
  {id:'sec',t:'sel',l:v=>RC[S(v,'com')].secL||'우선 섹터 (NOC 대분류)',o:v=>RC[S(v,'com')].sec.concat(RC[S(v,'com')].nos?[]:[[0,'우선 섹터 아님']])},
  {id:'occ',t:'sel',l:v=>RC[S(v,'com')].occL||'우선 직종 (NOC)',o:v=>RC[S(v,'com')].occ,h:v=>RC[S(v,'com')].occH||'목록에 없는 직종은 섹터 점수만 인정'}]],
 ['② 근무 경력','최대 25',[
  {id:'exp',t:'sel',l:'최근 3년 내 관련 경력',h:'풀타임 1년 = 1,560시간, 잡오퍼 TEER에 맞는 경력',o:[[25,'4년 이상'],[20,'3년'],[15,'2년'],[10,'1년'],[10,'유학생 경력 면제 (현지 공립 졸업생)'],[0,'1년 미만 (자격 미달)']]}]],
 ['③ 언어','최대 25',[
  {id:'teer',t:'sel',l:'잡오퍼 TEER',np:1,d:1,o:[[0,'TEER 0 또는 1'],[0,'TEER 2 또는 3'],[0,'TEER 4 또는 5']],h:'NOC 코드 두 번째 자리'},
  {id:'clb',t:'sel',l:'영어 또는 불어 (4개 영역 모두)',o:[[v=>[25,25,25][S(v,'teer')],'CLB 9 이상'],[v=>[20,25,25][S(v,'teer')],'CLB 8'],[v=>[15,20,25][S(v,'teer')],'CLB 7'],[v=>[10,15,20][S(v,'teer')],'CLB 6'],[v=>[0,10,15][S(v,'teer')],'CLB 5'],[v=>[0,0,10][S(v,'teer')],'CLB 4'],[0,'CLB 4 미만']]}]],
 ['④ 학력','최대 25',[
  {id:'edu',t:'sel',l:'최종 학력',h:'해외 학력은 ECA 필요',o:[[25,'석사 또는 박사'],[20,'학사 (3년 이상)'],[15,'1년 이상 post-secondary (디플로마·트레이드 포함)'],[10,'고등학교 졸업'],[0,'고졸 미만 (자격 미달)']]}]],
 ['⑤ 정착 의사·가산점','최대 25',[
  {id:'intent',t:'chk',p:10,l:'정착 의사서 제출 (필수 · 직접 작성)'},
  {id:'prev',t:'sel',l:'커뮤니티 내 과거 근무·학업',d:0,o:[[0,'없음'],[2,'1년'],[4,'2년'],[6,'3년 이상']]},
  {id:'fam',t:'chk',p:2,l:'커뮤니티 거주 가까운 가족 (12개월 이상, 시민권자·영주권자)'},
  {id:'vol',t:'chk',p:2,l:'커뮤니티 봉사활동·전문 네트워크'},
  {id:'prop',t:'chk',p:2,l:'커뮤니티 내 임차 또는 주택 소유'},
  {id:'sp',t:'chk',p:3,l:'배우자 커뮤니티 내 6개월 이상 근무·학업'}]]
 ],
 calc:(v,P,C)=>{const c=RC[S(v,'com')];const job=Math.min(25,P('sec')+P('occ')),ex=P('exp'),la=P('clb'),ed=P('edu');
  const bonus=Math.min(15,P('prev')+C('fam')+C('vol')+C('prop')+C('sp')),it=C('intent')+bonus;
  const secs=[['잡오퍼',job,25],['근무 경력',ex,25],['언어',la,25],['학력',ed,25],['정착 의사·가산점',it,25]];
  const low=secs.filter(s=>s[1]<10).map(s=>s[0]);
  return{secs,warn:low.length?[`각 요소가 최소 10점 이상이어야 합니다: ${low.join(', ')}`]:[],
   notes:[`${c.short}: ${c.cut}`].concat(c.note?[c.note]:[],['가산점 항목은 North Bay·West Kootenay 공개 배점표 기준이며, 커뮤니티별로 다를 수 있음','Steinbach·Altona/Rhineland·Brandon(MB), Moose Jaw(SK)는 선착순, Sault Ste. Marie(ON)는 체크리스트 심사로 점수제 아님','RCIP는 2027년 1월 1일부터 같은 14개 커뮤니티로 정식 프로그램 전환'])}}},
{id:'ns',draw:[null,null,'노바스코샤는 공개 드로우 결과를 발표하지 않고 후보에게 직접 초청을 보냅니다.'],name:'NS',ko:'노바스코샤',info:1,prog:'점수제 없음 — 우선순위 기반 EOI',
 src:[['Live in Nova Scotia','https://liveinnovascotia.com/node/43']],
 body:`<p>노바스코샤는 공개된 점수 배점표가 없습니다. 2026년 2월 18일부터 NSNP가 4개 통합 스트림(Skilled Worker, Nova Scotia Graduate, Nova Scotia Express Entry, Entrepreneur)으로 정리되었고, 모든 신청은 EOI 제출 후 주정부가 노동시장 우선순위에 맞는 후보를 골라 초청하는 방식입니다.</p>
<h3>확인할 점</h3><ul><li>2026년 우선 분야는 보건, 트레이드 등 특정 산업 중심입니다.</li><li>EOI는 2026년 5월 1일부터 12개월간 유효합니다.</li><li>Express Entry 프로필 보유자에게 주정부가 직접 관심 통지(NOI)를 보내기도 합니다.</li><li>2026년 9월 1일부터 선정 후 신청비(근로자 $1,000)가 부과됩니다.</li></ul>`},
{id:'nl',draw:['NL EOI 안내 (ITA 업데이트 메뉴)','https://www.gov.nl.ca/immigration/expression-of-interest-model-overview/','회차별 초청 인원 공개, 점수 커트라인 없음'],name:'NL',ko:'뉴펀들랜드 래브라도',info:1,prog:'점수제 없음 — EOI 기반 선발',
 src:[['Office of Immigration, NL','https://www.gov.nl.ca/immigration/']],
 body:`<p>뉴펀들랜드 래브라도는 2025년 2월부터 NLPNP와 대서양 이민 프로그램(AIP) 모두 EOI로 시작하지만, 숫자로 순위를 매기는 공개 배점표는 없습니다. 주정부가 직종, 잡오퍼, 지역 수요 등 우선순위에 따라 초청합니다.</p>
<h3>확인할 점</h3><ul><li>2026년 들어 26회 이상 드로우를 진행했고, 잡오퍼 보유 숙련 근로자 중심입니다.</li><li>TEER 4·5 직종도 Express Entry 없이 지명받을 수 있는 몇 안 되는 주입니다.</li></ul>`},
{id:'yt',draw:['Yukon Nominee Program','https://yukon.ca/yukon-nominee-program','연 2회 접수 후 초청 결과를 공지로 발표'],name:'YT',ko:'유콘',info:1,prog:'신청자용 공개 배점표 없음 — 고용주 EOI',
 src:[['Yukon Nominee Program','https://yukon.ca/yukon-nominee-program']],
 body:`<p>유콘은 고용주가 연 2회 접수 기간에 EOI를 제출하고, 그해 우선순위에 부합하는지에 따라 점수를 매겨 상위 고용주를 초청합니다. 신청자가 직접 계산할 수 있는 배점표는 공개되어 있지 않습니다.</p>
<h3>2026년 우선순위</h3><ul><li>규제 보건 전문직</li><li>유콘 농촌 지역 고용주</li><li>유콘에서 1년 이상 거주·근무한 외국인 등</li></ul><p>2026년 배정은 282명이며, 2026년 접수는 1월 19~30일과 7월 6~17일이었습니다.</p>`},
{id:'nu',draw:[null,null,null],name:'NU',ko:'누나부트',info:1,prog:'주정부 이민 프로그램 없음',src:[],
 body:`<p>누나부트는 자체 주정부 지명 프로그램(PNP)을 운영하지 않습니다. 누나부트로 이주하려면 Express Entry 등 연방 이민 프로그램을 이용해야 합니다.</p><p>퀘벡 역시 별도 선발 제도(PSTQ 등)를 운영하므로 이 계산기에서는 제외했습니다.</p>`}
];

const $=s=>document.querySelector(s);
let store={};try{store=JSON.parse(localStorage.getItem('pnpcalc-v1')||'{}')}catch(e){store={}}
const save=()=>{try{localStorage.setItem('pnpcalc-v1',JSON.stringify(store))}catch(e){}};
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

const ORDER=['bc','ab','sk','on','mb','rcip','nbee','nbsw','pei','nt','ns','nl','yt','nu'];
PROV.sort((a,b)=>ORDER.indexOf(a.id)-ORDER.indexOf(b.id));
const fieldsOf=p=>p.groups.flatMap(g=>g[2]);
const OP=(f,v)=>typeof f.o==='function'?f.o(v):f.o;
const LB=(f,v)=>typeof f.l==='function'?f.l(v):f.l;
const RV=(p,k,v)=>typeof p[k]==='function'?p[k](v):p[k];
const defIdx=(f,v)=>{if(f.d!=null)return f.d;let b=0,bp=Infinity;OP(f,v).forEach((o,i)=>{const x=pt(o[0],v);if(x<=bp){bp=x;b=i}});return b};
const initVals=p=>{const v={};fieldsOf(p).forEach(f=>{v[f.id]=f.t==='sel'?defIdx(f,v):f.t==='chk'?false:''});return v};
const valsOf=p=>{const base=initVals(p);store[p.id]=Object.assign(base,store[p.id]||{});return store[p.id]};

$('#tabs').innerHTML=PROV.map(p=>`<button role="tab" id="t-${p.id}" data-id="${p.id}" class="${p.info?'info':''}" aria-selected="false"><span>${esc(p.name)}</span><small>${esc(p.ko)}</small></button>`).join('');

let cur=null;
function show(id){
 const p=PROV.find(x=>x.id===id)||PROV[0];cur=p;
 document.querySelectorAll('.tabs button').forEach(b=>b.setAttribute('aria-selected',b.dataset.id===p.id));
 const tb=document.getElementById('t-'+p.id);if(tb)tb.scrollIntoView({block:'nearest',inline:'nearest'});
 const v=p.info?{}:valsOf(p);
 const srcL=RV(p,'src',v)||[],drw=RV(p,'draw',v),MIN=RV(p,'min',v),minText=RV(p,'minText',v);
 const src=srcL.length?`<p class="src">공식 출처: ${srcL.map(s=>`<a href="${s[1]}" target="_blank" rel="noopener">${esc(s[0])}</a>`).join(' · ')}</p>`:'';
 const dr=drw&&(drw[0]||drw[2])?`<div class="draw"><h3>선발 결과 보기</h3>${drw[2]?`<p>${esc(drw[2])}</p>`:''}${drw[1]?`<a class="dl" href="${drw[1]}" target="_blank" rel="noopener">${esc(drw[0])} ↗</a>`:''}</div>`:'';
 if(p.info){$('#main').innerHTML=`<section class="infosec"><div class="phead"><h2>${esc(p.ko)} (${esc(p.name)})</h2><p>${esc(p.prog)}</p></div>${p.body}${dr}${src}</section><aside></aside>`;$('#dock').hidden=true;return}
 $('#dock').hidden=false;
 const form=p.groups.map(g=>`<section class="grp"><h3>${esc(g[0])}<span>${esc(g[1])}</span></h3>${g[2].map(f=>{
  const k='f-'+p.id+'-'+f.id,l=esc(LB(f,v)),h=f.h?`<div class="h">${esc(typeof f.h==='function'?f.h(v):f.h)}</div>`:'';
  if(f.t==='sel')return`<div class="fld" data-w="${f.id}"><label for="${k}">${l}</label><select id="${k}" data-k="${f.id}">${OP(f,v).map((o,i)=>`<option value="${i}"></option>`).join('')}</select>${h}</div>`;
  if(f.t==='num')return`<div class="fld" data-w="${f.id}"><label for="${k}">${l}</label><div class="numrow"><input id="${k}" type="number" min="0" step="0.01" inputmode="decimal" placeholder="${esc(f.ph||'')}" data-k="${f.id}"><b data-after="${f.id}"></b></div>${h}</div>`;
  return`<label class="chk" data-w="${f.id}"><input type="checkbox" id="${k}" data-k="${f.id}"><span>${l}</span><b data-pt="${f.id}"></b></label>`}).join('')}</section>`).join('');
 $('#main').innerHTML=`<section><div class="phead"><h2>${esc(p.ko)} (${esc(p.name)})</h2><p>${esc(p.prog)}</p>
  <div class="meta"><span>만점 ${p.max.toLocaleString()}점</span><span>${esc(minText)}</span><span>기준: ${esc(p.date)}</span></div></div>${form}${dr}${src}</section>
  <aside id="score"><div class="card" aria-live="polite"><p class="lab">예상 점수</p><div class="big"><strong id="tot">0</strong><span>/ ${p.max.toLocaleString()}점</span></div>
  <div class="meter"><i id="mbar"></i>${MIN?`<em style="left:${MIN/p.max*100}%"></em>`:''}</div>
  <div class="mlab"><span>0</span>${MIN?`<span>최소 ${MIN}점</span>`:''}<span>${p.max.toLocaleString()}</span></div>
  <div id="pill"></div><div id="warn"></div><div class="rows" id="rows"></div><div id="sub"></div><ul class="notes" id="notes"></ul>
  <div class="acts"><button class="btn pri" id="copy" type="button">결과 복사</button><button class="btn" id="reset" type="button">초기화</button></div></div></aside>`;
 fieldsOf(p).forEach(f=>{const el=$(`[data-k="${f.id}"]`);if(f.t==='sel')el.value=v[f.id];else if(f.t==='chk')el.checked=!!v[f.id];else el.value=v[f.id]});
 $('#main').oninput=e=>{const k=e.target.dataset.k;if(!k)return;const f=fieldsOf(p).find(x=>x.id===k);
  v[k]=f.t==='sel'?+e.target.value:f.t==='chk'?e.target.checked:e.target.value;
  if(f.reset){f.reset.forEach(r=>{const rf=fieldsOf(p).find(x=>x.id===r);v[r]=defIdx(rf,v)});save();show(p.id);const n=$(`[data-k="${k}"]`);if(n)n.focus();return}
  save();update()};
 $('#reset').onclick=()=>{store[p.id]=initVals(p);save();show(p.id)};
 $('#copy').onclick=async e=>{const r=compute(p),M=RV(p,'min',v);const txt=`[${p.ko} ${p.name}] ${p.prog}${p.tag?' · '+p.tag(v):''}\n예상 점수: ${r.total} / ${p.max}점${M?` (최소 ${M}점)`:''}\n`+r.secs.map(s=>`- ${s[0]}: ${s[1]}${s[2]?' / '+s[2]:''}`).join('\n')+(r.sub?`\n${r.sub.t}: ${r.sub.total} / ${r.sub.max}점 (최소 ${r.sub.min}점)`:'')+`\n기준: ${p.date}`;
  let ok=false;try{await navigator.clipboard.writeText(txt);ok=true}catch(err){try{const ta=document.createElement('textarea');ta.value=txt;ta.style.position='fixed';ta.style.opacity='0';document.body.appendChild(ta);ta.select();ok=document.execCommand('copy');ta.remove()}catch(e2){}}e.target.textContent=ok?'복사됨':'복사 불가';setTimeout(()=>e.target.textContent='결과 복사',1600)};
 update();
}
function compute(p){const v=store[p.id];const F={};fieldsOf(p).forEach(f=>F[f.id]=f);
 const P=k=>{const f=F[k],os=OP(f,v);const o=os[v[k]]||os[0];return pt(o[0],v)};
 const C=k=>v[k]?pt(F[k].p,v):0;
 const r=p.calc(v,P,C);r.total=Math.max(0,r.secs.reduce((a,s)=>a+s[1],0));r.warn=r.warn||[];r.notes=r.notes||[];return r}
function update(){const p=cur,v=store[p.id],MIN=RV(p,'min',v),minText=RV(p,'minText',v);
 fieldsOf(p).forEach(f=>{const w=$(`[data-w="${f.id}"]`);if(w)w.hidden=f.show?!f.show(v):false;
  if(f.t==='sel'){const el=$(`[data-k="${f.id}"]`);OP(f,v).forEach((o,i)=>{if(el.options[i])el.options[i].textContent=f.np?o[1]:`${o[1]}  ·  ${pt(o[0],v)}점`})}
  if(f.t==='chk'){const x=pt(f.p,v);$(`[data-pt="${f.id}"]`).textContent=(x>0?'+':'')+x+'점'}
  if(f.t==='num'){$(`[data-after="${f.id}"]`).textContent='= '+f.after(v)}});
 const r=compute(p);
 $('#tot').textContent=r.total.toLocaleString();$('#mbar').style.width=Math.min(100,r.total/p.max*100)+'%';
 $('#dockScore').textContent=r.total.toLocaleString();$('#dockMax').textContent='/ '+p.max.toLocaleString()+'점';$('#dockName').textContent=p.ko+' '+p.name;
 $('#pill').innerHTML=MIN?(r.total>=MIN&&!r.warn.length?`<span class="pill ok">최소 ${MIN}점 충족</span>`:(r.total>=MIN?`<span class="pill no">점수는 충족 · 자격 요건 미충족</span>`:`<span class="pill no">최소 ${MIN}점까지 ${MIN-r.total}점 부족</span>`)):`<span class="pill na">${esc(minText)}</span>`;
 $('#warn').innerHTML=r.warn.map(w=>`<p class="warn">${esc(w)}</p>`).join('');
 $('#rows').innerHTML=r.secs.map(s=>{const neg=s[1]<0;const w=neg?Math.min(100,-s[1]/200*100):s[2]?Math.min(100,s[1]/s[2]*100):0;
  return`<div class="row${neg?' neg':''}"><span>${esc(s[0])}</span><b>${s[1]}${s[2]?' / '+s[2]:''}</b><div class="bar"><i style="width:${w}%"></i></div></div>`}).join('');
 const sb=r.sub;$('#sub').innerHTML=sb?`<div class="sub"><div class="subh"><span>${esc(sb.t)}</span><b>${sb.total} / ${sb.max}점</b></div>
  <div class="meter sm"><i style="width:${Math.min(100,sb.total/sb.max*100)}%"></i><em style="left:${sb.min/sb.max*100}%"></em></div>
  <span class="pill ${sb.ok&&sb.total>=sb.min?'ok':'no'}">${sb.ok?(sb.total>=sb.min?`최소 ${sb.min}점 충족`:`최소 ${sb.min}점까지 ${sb.min-sb.total}점 부족`):esc(sb.bad)}</span>
  <div class="rows">${sb.rows.map(x=>`<div class="row"><span>${esc(x[0])}</span><b>${x[1]} / ${x[2]}</b><div class="bar"><i style="width:${Math.min(100,x[1]/x[2]*100)}%"></i></div></div>`).join('')}</div></div>`:'';
 $('#notes').innerHTML=r.notes.map(n=>`<li>${esc(n)}</li>`).join('');
}
const go=id=>{show(id);try{history.replaceState(null,'','#'+id)}catch(err){}};
$('#tabs').onclick=e=>{const b=e.target.closest('button');if(b){go(b.dataset.id)}};
$('#tabs').onkeydown=e=>{if(!['ArrowLeft','ArrowRight'].includes(e.key))return;const i=PROV.indexOf(cur)+(e.key==='ArrowRight'?1:-1);const n=PROV[(i+PROV.length)%PROV.length];go(n.id);document.getElementById('t-'+n.id).focus()};
$('#dock').onclick=()=>{const s=$('#score');if(s)s.scrollIntoView({behavior:'smooth'})};
const route=()=>show((location.hash||'').slice(1)||'bc');
route();
}
</script>
</body>
</html>
'''
    components.html(PNP_CALC_HTML, height=1600, scrolling=True)
