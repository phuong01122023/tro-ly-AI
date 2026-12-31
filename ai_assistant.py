import asyncio
import base64
import contextlib
from datetime import datetime, timedelta, timezone
import difflib
from io import BytesIO, StringIO
import ipaddress
import json
import os
import re
import socket
import tempfile
import time
from urllib.parse import quote, urljoin, urlparse
import uuid

from bs4 import BeautifulSoup
from ddgs import DDGS
from docx import Document
import edge_tts
import ezdxf
from google import genai
from google.genai import types
from groq import Groq
import matplotlib.pyplot as plt
from moviepy import VideoFileClip
from openai import OpenAI
import openpyxl
import pandas as pd
import pdfplumber
from PIL import Image
from pptx import Presentation
from pypdf import PdfReader
import qrcode
import requests
import streamlit as st
from tavily import TavilyClient
from youtube_transcript_api import YouTubeTranscriptApi

# -------------------- 1. THỜI GIAN THỰC (VIỆT NAM) --------------------
def get_vietnam_time_str() -> str:
  vn_tz = timezone(timedelta(hours=7))
  now = datetime.now(vn_tz)
  days_vn = {
      0: "Thứ Hai",
      1: "Thứ Ba",
      2: "Thứ Tư",
      3: "Thứ Năm",
      4: "Thứ Sáu",
      5: "Thứ Bảy",
      6: "Chủ Nhật",
  }
  return (
      f"{days_vn[now.weekday()]}, ngày {now.strftime('%d/%m/%Y')}, lúc"
      f" {now.strftime('%H:%M:%S')} (Giờ Việt Nam, UTC+7)"
  )
# -------------------- 2. LƯU TRỮ VĨNH VIỄN (GITHUB CLOUD) & RAG TÀI LIỆU DÀI --------------------
SESSIONS_FILE = "chat_sessions_v16.json"
MEMORY_FILE = "long_term_memory_v16.json"

def github_sync_read(filename: str) -> dict | None:
  token = st.secrets.get("GITHUB_TOKEN", "").strip()
  repo = st.secrets.get("GITHUB_REPO", "").strip()
  if not token or not repo:
    return None
  url = "/".join(
      ["https:/", "https://github.com", "repos", repo, "contents", filename]
  )
  headers = {
      "Authorization": f"token {token}",
      "Accept": "application/vnd.github.v3+json",
  }
  try:
    res = requests.get(url, headers=headers, timeout=8)
    if res.status_code == 200:
      content_b64 = res.json().get("content", "")
      decoded = base64.b64decode(content_b64).decode("utf-8")
      return json.loads(decoded)
  except Exception:
    pass
  return None

def github_sync_write(filename: str, payload: dict) -> None:
  token = st.secrets.get("GITHUB_TOKEN", "").strip()
  repo = st.secrets.get("GITHUB_REPO", "").strip()
  if not token or not repo:
    return
  url = "/".join(
      ["https:/", "https://github.com", "repos", repo, "contents", filename]
  )
  headers = {
      "Authorization": f"token {token}",
      "Accept": "application/vnd.github.v3+json",
  }
  try:
    sha = None
    get_res = requests.get(url, headers=headers, timeout=8)
    if get_res.status_code == 200:
      sha = get_res.json().get("sha")
    encoded_str = base64.b64encode(
        json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
    ).decode("utf-8")
    body = {
        "message": f"Auto-sync {filename}",
        "content": encoded_str,
    }
    if sha:
      body["sha"] = sha
    requests.put(url, headers=headers, json=body, timeout=10)
  except Exception:
    pass
def load_all_sessions() -> dict:
  cloud_data = github_sync_read(SESSIONS_FILE)
  if isinstance(cloud_data, dict) and cloud_data:
    return cloud_data
  if os.path.exists(SESSIONS_FILE):
    try:
      with open(SESSIONS_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
        if isinstance(data, dict) and data:
          return data
    except Exception:
      pass
  default_id = str(uuid.uuid4())[:8]
  return {
      default_id: {
          "title": "Cuộc trò chuyện mới",
          "created_at": get_vietnam_time_str(),
          "messages": [],
          "doc_context": "",
          "doc_names": [],
      }
  }

def save_all_sessions(sessions: dict) -> None:
  try:
    clean_sessions = {}
    for sid, sdata in sessions.items():
      clean_msgs = []
      for m in sdata.get("messages", []):
        clean_msgs.append({"role": m["role"], "content": m["content"]})
      clean_sessions[sid] = {
          "title": sdata.get("title", "Cuộc trò chuyện mới"),
          "created_at": sdata.get("created_at", ""),
          "messages": clean_msgs,
          "doc_context": sdata.get("doc_context", "")[:250000],
          "doc_names": sdata.get("doc_names", []),
      }
    with open(SESSIONS_FILE, "w", encoding="utf-8") as f:
      json.dump(clean_sessions, f, ensure_ascii=False, indent=2)
    github_sync_write(SESSIONS_FILE, clean_sessions)
  except Exception:
    pass

def load_persistent_memory() -> str:
  cloud_mem = github_sync_read(MEMORY_FILE)
  if isinstance(cloud_mem, dict) and "memory" in cloud_mem:
    return cloud_mem.get("memory", "")
  if os.path.exists(MEMORY_FILE):
    try:
      with open(MEMORY_FILE, "r", encoding="utf-8") as f:
        return json.load(f).get("memory", "")
    except Exception:
      pass
  return ""

def save_persistent_memory(memory_text: str) -> None:
  try:
    payload = {"memory": memory_text}
    with open(MEMORY_FILE, "w", encoding="utf-8") as f:
      json.dump(payload, f, ensure_ascii=False, indent=2)
    github_sync_write(MEMORY_FILE, payload)
  except Exception:
    pass

def retrieve_relevant_doc_chunks(
    full_doc: str, query: str, max_chars: int = 55000
) -> str:
  if len(full_doc) <= max_chars:
    return full_doc
  chunk_size = 2500
  overlap = 300
  chunks = []
  for i in range(0, len(full_doc), chunk_size - overlap):
    chunks.append(full_doc[i : i + chunk_size])

  keywords = set(re.findall(r"\w{3,}", query.lower()))
  scored = []
  for idx, ch in enumerate(chunks):
    ch_lower = ch.lower()
    score = sum(ch_lower.count(kw) for kw in keywords)
    scored.append((score, idx, ch))

  scored.sort(key=lambda x: (-x[0], x[1]))
  selected_indices = sorted([item[1] for item in scored[:20]])
  for head_idx in (0, 1):
    if head_idx < len(chunks) and head_idx not in selected_indices:
      selected_indices.insert(0, head_idx)
  selected_indices = sorted(list(set(selected_indices)))
  return "\n\n...[Trích đoạn liên quan]...\n\n".join(
      [chunks[i] for i in selected_indices]
  )[:max_chars]
# -------------------- 3. ĐỌC WEBSITE & PHỤ ĐỀ YOUTUBE --------------------
def is_public_host(hostname: str) -> bool:
  try:
    ip_addresses = [ipaddress.ip_address(hostname)]
  except ValueError:
    try:
      ip_addresses = [
          ipaddress.ip_address(item[4][0])
          for item in socket.getaddrinfo(hostname, None)
      ]
    except socket.gaierror:
      return False
  return bool(ip_addresses) and all(ip.is_global for ip in ip_addresses)

def validate_public_url(url: str) -> str:
  url = url.strip()
  if not url:
    raise ValueError("Chưa nhập đường link.")
  if not urlparse(url).scheme:
    url = "https://" + url
  parsed = urlparse(url)
  if parsed.scheme not in ("http", "https"):
    raise ValueError("Chỉ hỗ trợ http:// hoặc https://.")
  if not parsed.hostname or parsed.username or parsed.password:
    raise ValueError("Đường link không hợp lệ.")
  if parsed.port not in (None, 80, 443):
    raise ValueError("Chỉ hỗ trợ cổng 80 hoặc 443.")
  if not is_public_host(parsed.hostname):
    raise ValueError("Website không truy cập được.")
  return url

def fetch_website_text(url: str) -> tuple[str, str]:
  current_url = validate_public_url(url)

  yt_match = re.search(
      r"(?:youtube\.com/watch\?v=|youtu\.be/|youtube\.com/shorts/)([a-zA-Z0-9_-]{11})",
      current_url,
  )
  if yt_match:
    video_id = yt_match.group(1)
    try:
      ytt_api = YouTubeTranscriptApi()
      transcript_list = ytt_api.list(video_id)
      transcript = next(iter(transcript_list))
      fetched_data = transcript.fetch()
      full_transcript = " ".join([s.text for s in fetched_data])
      if full_transcript.strip():
        return f"YouTube Video ({video_id})", full_transcript[:60000]
    except Exception:
      pass
    raise ValueError(
        "Video này không bật phụ đề công khai. Hãy tải tệp MP4/MP3 về máy và"
        " đính kèm vào khung chat để AI phân tích nhé!"
    )

  headers = {
      "User-Agent": "Mozilla/5.0 (compatible; MaxAIAssistant/16.0)",
      "Accept": "text/html,application/xhtml+xml,text/plain",
  }
  with requests.Session() as session:
    for _ in range(5):
      current_url = validate_public_url(current_url)
      response = session.get(
          current_url, headers=headers, timeout=(6, 12), allow_redirects=False
      )
      if response.is_redirect or response.is_permanent_redirect:
        location = response.headers.get("Location")
        if not location:
          raise ValueError("Lỗi chuyển hướng.")
        current_url = urljoin(current_url, location)
        continue
      response.raise_for_status()
      content_type = response.headers.get("Content-Type", "").lower()
      if "text/html" in content_type or "application/xhtml+xml" in content_type:
        soup = BeautifulSoup(response.content, "html.parser")
        for el in soup([
            "script",
            "style",
            "noscript",
            "svg",
            "nav",
            "footer",
            "header",
            "aside",
            "form",
        ]):
          el.decompose()
        title = soup.title.get_text(" ", strip=True) if soup.title else ""
        main_content = (
            soup.find("main") or soup.find("article") or soup.body or soup
        )
        page_text = main_content.get_text(separator="\n", strip=True)
      elif "text/plain" in content_type:
        title = current_url
        response.encoding = response.encoding or response.apparent_encoding
        page_text = response.text
      else:
        raise ValueError("Không hỗ trợ định dạng này.")
      lines = [
          line.strip() for line in page_text.splitlines() if line.strip()
      ]
      page_text = "\n".join(lines)
      if not page_text:
        raise ValueError("Trang web trống.")
      return title or current_url, page_text[:60000]
  raise ValueError("Chuyển hướng quá nhiều lần.")
# -------------------- 4. ĐỌC CAD (DXF) & GIỌNG NÓI 2 CHIỀU --------------------
def parse_dxf_cad_file(file_bytes: bytes) -> str:
  with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
    tmp.write(file_bytes)
    tmp_path = tmp.name
  try:
    doc = ezdxf.readfile(tmp_path)
    msp = doc.modelspace()
    layers = [layer.dxf.name for layer in doc.layers]
    texts = []
    dimensions = []
    entity_counts = {}

    for entity in msp:
      etype = entity.dxftype()
      entity_counts[etype] = entity_counts.get(etype, 0) + 1
      if etype == "TEXT":
        val = entity.dxf.text.strip()
        if val:
          texts.append(f"[Layer {entity.dxf.layer}] {val}")
      elif etype == "MTEXT":
        val = entity.text.strip()
        if val:
          texts.append(f"[Layer {entity.dxf.layer}] {val}")
      elif etype == "DIMENSION":
        meas = getattr(entity.dxf, "actual_measurement", None)
        override = getattr(entity.dxf, "text", "")
        if meas is not None:
          dimensions.append(
              f"[Layer {entity.dxf.layer}] Kích thước đo: {round(meas, 2)}"
              f" {override}"
          )

    summary = [
        f"Phiên bản AutoCAD DXF: {doc.dxfversion}",
        f"Danh sách Layers ({len(layers)}): {', '.join(layers[:40])}",
        f"Thống kê đối tượng vẽ: {entity_counts}",
        "\n--- GHI CHÚ KỸ THUẬT TRONG BẢN VẼ ---",
        "\n".join(texts[:150]) if texts else "(Không có ghi chú chữ)",
        "\n--- THÔNG SỐ KÍCH THƯỚC (DIMENSIONS) ---",
        (
            "\n".join(dimensions[:100])
            if dimensions
            else "(Không có đường đo kích thước)"
        ),
    ]
    return "\n".join(summary)
  finally:
    if os.path.exists(tmp_path):
      os.remove(tmp_path)

def transcribe_audio_groq(
    file_name: str, file_bytes: bytes, groq_api_key: str
) -> str:
  if not groq_api_key.strip():
    raise ValueError("Cần có GROQ_API_KEY để nhận diện giọng nói / âm thanh.")
  g_client = Groq(api_key=groq_api_key.strip())
  transcription = g_client.audio.transcriptions.create(
      file=(file_name, file_bytes),
      model="whisper-large-v3-turbo",
      response_format="text",
  )
  return str(transcription).strip()

def text_to_speech_vietnamese(
    text: str, voice: str = "vi-VN-HoaiMyNeural"
) -> bytes | None:
  try:
    clean_text = re.sub(r"http\S+", "", text)
    clean_text = re.sub(r"[*#`_>\[\]()]", " ", clean_text)
    clean_text = re.sub(r"\s+", " ", clean_text).strip()[:2500]
    if not clean_text:
      return None

    async def _generate():
      communicate = edge_tts.Communicate(clean_text, voice)
      audio_data = b""
      async for chunk in communicate.stream():
        if chunk["type"] == "audio":
          audio_data += chunk["data"]
      return audio_data

    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    result_bytes = loop.run_until_complete(_generate())
    loop.close()
    return result_bytes if result_bytes else None
  except Exception:
    return None
# -------------------- 5. TÌM KIẾM, PYTHON, XUẤT WORD & VẼ ẢNH --------------------
def deep_multi_search(
    queries: list[str], tavily_key: str = "", max_per_query: int = 3
) -> tuple[list[dict], str]:
  valid_queries = [q.strip() for q in queries if q and q.strip()][:3]
  if not valid_queries:
    return [], ""

  all_sources = []
  seen_urls = set()
  engine_name = "DuckDuckGo"

  if tavily_key.strip():
    try:
      tavily = TavilyClient(api_key=tavily_key.strip())
      for q in valid_queries:
        res = tavily.search(
            query=q,
            search_depth="advanced",
            max_results=max_per_query,
        )
        for item in res.get("results", []):
          url = item.get("url", "").strip()
          if url and url not in seen_urls:
            seen_urls.add(url)
            all_sources.append({
                "title": item.get("title", "Nguồn tin").strip(),
                "url": url,
                "content": item.get("content", "")[:1600],
            })
      if all_sources:
        return all_sources, "Tavily Deep Search"
    except Exception:
      pass

  for q in valid_queries:
    try:
      results = DDGS().text(q, region="vn-vi", max_results=max_per_query)
      for item in results or []:
        url = item.get("href") or item.get("url")
        snippet = (item.get("body") or item.get("snippet") or "").strip()
        if url and snippet and url not in seen_urls:
          seen_urls.add(url)
          all_sources.append({
              "title": (item.get("title") or "Nguồn web").strip(),
              "url": url,
              "content": snippet,
          })
    except Exception:
      continue

  return all_sources, engine_name

def format_sources_for_ai(sources: list[dict]) -> str:
  return "\n\n".join([
      f"[NGUỒN {i}] {s['title']}\nURL: {s['url']}\nNội dung: {s['content']}"
      for i, s in enumerate(sources, start=1)
  ])

def create_word_file(content: str) -> bytes:
  doc = Document()
  doc.add_heading("Báo Cáo Từ Siêu Trợ Lý AI V16.0", level=1)
  doc.add_paragraph(f"Thời gian xuất: {get_vietnam_time_str()}")
  doc.add_paragraph("-" * 40)
  for line in content.split("\n"):
    if line.strip():
      doc.add_paragraph(line)
  buffer = BytesIO()
  doc.save(buffer)
  buffer.seek(0)
  return buffer.getvalue()

def execute_ai_python_code(
    code_str: str, df_dict: dict
) -> tuple[str, BytesIO | None]:
  output_buffer = StringIO()
  chart_buffer = None
  plt.clf()
  plt.close("all")
  safe_globals = {
      "__builtins__": {
          "print": print,
          "range": range,
          "len": len,
          "sum": sum,
          "min": min,
          "max": max,
          "round": round,
          "abs": abs,
          "sorted": sorted,
          "enumerate": enumerate,
          "zip": zip,
          "list": list,
          "dict": dict,
          "set": set,
          "tuple": tuple,
          "int": int,
          "float": float,
          "str": str,
          "bool": bool,
      },
      "pd": pd,
      "plt": plt,
      "dfs": df_dict,
  }
  try:
    with contextlib.redirect_stdout(output_buffer):
      exec(code_str, safe_globals, {})
    if plt.get_fignums():
      chart_buffer = BytesIO()
      plt.savefig(chart_buffer, format="png", bbox_inches="tight", dpi=150)
      chart_buffer.seek(0)
      plt.close("all")
    return (
        output_buffer.getvalue().strip() or "(Đã chạy xong)",
        chart_buffer,
    )
  except Exception as exc:
    return f"Lỗi Python: {exc}", None

def generate_pro_image(prompt_en: str) -> tuple[bytes | None, str]:
  clean_prompt = re.sub(r"[^\w\s,.-]", "", prompt_en).strip()
  if not clean_prompt or any(ord(c) > 127 for c in clean_prompt):
    clean_prompt = (
        "candid natural photograph of a graceful Vietnamese woman in white ao"
        " dai, soft sunlight, realistic photography"
    )
  enhanced_prompt = (
      f"raw candid photograph of {clean_prompt}, natural lighting, 50mm lens,"
      " realistic texture, sharp focus"
  )
  encoded_prompt = quote(enhanced_prompt)
  seed = int(datetime.now().timestamp())
  headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
          " (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
      )
  }
  base_url = "/".join(
      ["https:/", "image.pollinations.ai", "prompt", encoded_prompt]
  )
  for p_model in ["flux-realism", "flux", ""]:
    try:
      m_param = f"&model={p_model}" if p_model else ""
      full_url = (
          f"{base_url}?width=1024&height=1024&seed={seed}&nologo=true{m_param}"
      )
      res = requests.get(full_url, headers=headers, timeout=45)
      if res.status_code == 200 and len(res.content) > 10000:
        label = p_model if p_model else "Standard"
        return res.content, f"Pollinations ({label})"
    except Exception:
      continue
  return None, "Máy chủ vẽ ảnh miễn phí đang bận tạm thời"
def convert_attached_files(
    attached_files: list, user_command: str
) -> list[tuple[str, bytes, str]]:
  """Chuyển đổi PDF -> Word/Excel, Đổi đuôi/Nén ảnh, Tách MP3 từ Video."""
  cmd = user_command.lower()
  converted_outputs = []

  for file in attached_files:
    fname = file.name
    fname_lower = fname.lower()
    base_name = os.path.splitext(fname)[0]
    raw_bytes = file.getvalue()

    try:
      if fname_lower.endswith(".pdf") and any(
          k in cmd
          for k in ["sang word", "thành word", "ra word", ".docx", "chuyển word"]
      ):
        reader = PdfReader(BytesIO(raw_bytes))
        doc = Document()
        doc.add_heading(f"Tài liệu chuyển đổi từ: {fname}", level=1)
        for i, page in enumerate(reader.pages, start=1):
          txt = page.extract_text() or ""
          if txt.strip():
            doc.add_paragraph(txt)
          if i < len(reader.pages):
            doc.add_page_break()
        buf = BytesIO()
        doc.save(buf)
        converted_outputs.append((
            f"{base_name}_converted.docx",
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ))

      elif fname_lower.endswith(".pdf") and any(
          k in cmd
          for k in [
              "sang excel",
              "thành excel",
              "ra excel",
              ".xlsx",
              "chuyển excel",
          ]
      ):
        buf = BytesIO()
        with pdfplumber.open(BytesIO(raw_bytes)) as pdf:
          with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            has_table = False
            for idx, page in enumerate(pdf.pages, start=1):
              tables = page.extract_tables()
              for t_idx, table in enumerate(tables, start=1):
                if table and len(table) > 1:
                  df = pd.DataFrame(table[1:], columns=table[0])
                  df.to_excel(
                      writer, sheet_name=f"Trang_{idx}_Bang_{t_idx}", index=False
                  )
                  has_table = True
            if not has_table:
              lines = []
              for page in pdf.pages:
                for line in (page.extract_text() or "").splitlines():
                  if line.strip():
                    lines.append({"Nội dung trích xuất": line.strip()})
              pd.DataFrame(lines or [{"Nội dung": "Trống"}]).to_excel(
                  writer, sheet_name="Du_Lieu_PDF", index=False
              )
        converted_outputs.append((
            f"{base_name}_converted.xlsx",
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ))

      elif fname_lower.endswith((".png", ".jpg", ".jpeg", ".webp")) and any(
          k in cmd
          for k in [
              "đổi đuôi",
              "sang jpg",
              "sang png",
              "sang webp",
              "nén ảnh",
              "giảm dung lượng",
          ]
      ):
        img = Image.open(BytesIO(raw_bytes))
        buf = BytesIO()
        if "png" in cmd:
          img.save(buf, format="PNG", optimize=True)
          converted_outputs.append(
              (f"{base_name}_new.png", buf.getvalue(), "image/png")
          )
        elif "webp" in cmd:
          img.save(buf, format="WEBP", quality=80)
          converted_outputs.append(
              (f"{base_name}_new.webp", buf.getvalue(), "image/webp")
          )
        else:
          if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
          img.save(buf, format="JPEG", quality=75, optimize=True)
          converted_outputs.append(
              (f"{base_name}_compressed.jpg", buf.getvalue(), "image/jpeg")
          )

      elif fname_lower.endswith((".mp4", ".mov", ".avi")) and any(
          k in cmd
          for k in [
              "tách âm thanh",
              "tách nhạc",
              "sang mp3",
              "thành mp3",
              "ra mp3",
              "audio",
          ]
      ):
        suffix = os.path.splitext(fname)[1] or ".mp4"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp_v:
          tmp_v.write(raw_bytes)
          v_path = tmp_v.name
        mp3_path = v_path + ".mp3"
        try:
          clip = VideoFileClip(v_path)
          if clip.audio is not None:
            clip.audio.write_audiofile(mp3_path, logger=None)
            clip.close()
            with open(mp3_path, "rb") as f_mp3:
              converted_outputs.append(
                  (f"{base_name}_audio.mp3", f_mp3.read(), "audio/mpeg")
              )
          else:
            clip.close()
        finally:
          if os.path.exists(v_path):
            os.remove(v_path)
          if os.path.exists(mp3_path):
            os.remove(mp3_path)
     # 5. EXCEL (.XLSX) & WORD (.DOCX) SANG PDF (.PDF) CHUẨN KHÍT 1 TRANG A3
      elif fname_lower.endswith((".xlsx", ".docx")) and "pdf" in cmd:
        import subprocess
        with tempfile.TemporaryDirectory() as tmp_dir:
          in_path = os.path.join(tmp_dir, fname)
          if fname_lower.endswith(".xlsx"):
            wb = openpyxl.load_workbook(BytesIO(raw_bytes))
            for key_name in list(wb.defined_names.keys()):
              if "print_area" in key_name.lower():
                del wb.defined_names[key_name]
            for ws in wb.worksheets:
              ws.print_area = None
              ws.row_breaks.brk = []
              ws.col_breaks.brk = []
              ws.page_setup.scale = None
              ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
              ws.page_setup.paperSize = ws.PAPERSIZE_A3
              ws.sheet_properties.pageSetUpPr.fitToPage = True
              ws.page_setup.fitToWidth = 1
              ws.page_setup.fitToHeight = 1
              ws.page_margins.top = 0.2
              ws.page_margins.bottom = 0.2
              ws.page_margins.left = 0.2
              ws.page_margins.right = 0.2

              # Xóa các ô chỉ chứa dấu cách thừa & nới đủ chiều cao cho ô nhiều dòng
              for r_idx in range(1, ws.max_row + 1):
                max_lines = 1
                for c_idx in range(1, ws.max_column + 1):
                  cell_val = ws.cell(r_idx, c_idx).value
                  if isinstance(cell_val, str) and not cell_val.strip():
                    ws.cell(r_idx, c_idx).value = None
                  elif cell_val is not None:
                    s_val = str(cell_val)
                    lines = s_val.count("\n") + 1 + (len(s_val) // 32)
                    if lines > max_lines:
                      max_lines = lines
                cur_h = ws.row_dimensions[r_idx].height or 18
                ws.row_dimensions[r_idx].height = max(cur_h + 6, max_lines * 14)
            wb.save(in_path)
            convert_arg = 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}'
          else:
            with open(in_path, "wb") as f_in:
              f_in.write(raw_bytes)
            convert_arg = "pdf"

          subprocess.run(
              [
                  "libreoffice",
                  "--headless",
                  "--convert-to",
                  convert_arg,
                  "--outdir",
                  tmp_dir,
                  in_path,
              ],
              check=True,
              timeout=45,
          )
          out_pdf_path = os.path.join(tmp_dir, f"{base_name}.pdf")
          if os.path.exists(out_pdf_path):
            with open(out_pdf_path, "rb") as f_out:
              converted_outputs.append(
                  (f"{base_name}_converted.pdf", f_out.read(), "application/pdf")
              )
    except Exception as conv_err:
      st.error(f"Lỗi chuyển đổi tệp {fname}: {conv_err}")

  return converted_outputs
# -------------------- 6. CÔNG CỤ ĐIỀU HÀNH CẤP CAO (ENTERPRISE TOOLS) --------------------
def compare_two_documents(
    name_a: str, text_a: str, name_b: str, text_b: str
) -> str:
  lines_a = [l.strip() for l in text_a.splitlines() if l.strip()]
  lines_b = [l.strip() for l in text_b.splitlines() if l.strip()]
  diff = list(
      difflib.unified_diff(
          lines_a, lines_b, fromfile=name_a, tofile=name_b, lineterm="", n=1
      )
  )
  if not diff:
    return "Hai tài liệu có nội dung văn bản giống hệt nhau 100%."
  return "\n".join(diff[:250])

def create_pptx_from_json(slides_data: list[dict], deck_title: str) -> bytes:
  prs = Presentation()
  title_slide = prs.slides.add_slide(prs.slide_layouts[0])
  title_slide.shapes.title.text = deck_title[:80]
  if len(title_slide.placeholders) > 1:
    title_slide.placeholders[1].text = (
        f"Biên soạn tự động bởi Siêu Trợ Lý Điều Hành V16.0\n{get_vietnam_time_str()}"
    )

  for s in slides_data[:15]:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = str(s.get("title", "Nội dung"))[:80]
    tf = slide.shapes.placeholders[1].text_frame
    tf.clear()
    bullets = s.get("bullets", [])
    for idx, b in enumerate(bullets[:6]):
      p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
      p.text = str(b)
      p.level = 0

  buf = BytesIO()
  prs.save(buf)
  buf.seek(0)
  return buf.getvalue()

def create_ics_calendar_file(
    summary: str,
    start_iso: str,
    duration_minutes: int = 60,
    description: str = "",
) -> bytes:
  dt_clean = re.sub(r"[-:]", "", start_iso.strip())
  if "T" not in dt_clean:
    dt_clean += "T090000"
  dt_start = dt_clean[:15]
  uid_str = f"{uuid.uuid4()}@trolyai.vn"
  ics_content = (
      "BEGIN:VCALENDAR\r\n"
      "VERSION:2.0\r\n"
      "PRODID:-//Sieu Tro Ly Dieu Hanh V16.0//VN\r\n"
      "BEGIN:VEVENT\r\n"
      f"UID:{uid_str}\r\n"
      f"DTSTAMP:{dt_start}\r\n"
      f"DTSTART:{dt_start}\r\n"
      f"DURATION:PT{duration_minutes}M\r\n"
      f"SUMMARY:{summary}\r\n"
      f"DESCRIPTION:{description}\r\n"
      "END:VEVENT\r\n"
      "END:VCALENDAR\r\n"
  )
  return ics_content.encode("utf-8")

def create_qr_code_image(data_text: str) -> bytes:
  qr = qrcode.QRCode(version=1, box_size=10, border=4)
  qr.add_data(data_text.strip())
  qr.make(fit=True)
  img = qr.make_image(fill_color="black", back_color="white")
  buf = BytesIO()
  img.save(buf, format="PNG")
  buf.seek(0)
  return buf.getvalue()

def merge_images_to_pdf(image_list: list[tuple[str, Image.Image]]) -> bytes:
  rgb_images = []
  for _, img in image_list:
    if img.mode in ("RGBA", "P"):
      rgb_images.append(img.convert("RGB"))
    else:
      rgb_images.append(img)
  buf = BytesIO()
  if rgb_images:
    rgb_images[0].save(
        buf, format="PDF", save_all=True, append_images=rgb_images[1:]
    )
  buf.seek(0)
  return buf.getvalue()
# -------------------- 7. KHÓA BẢO MẬT CÁ NHÂN & KHỞI TẠO GIAO DIỆN --------------------
st.set_page_config(page_title="Siêu Trợ Lý AI V16.0", page_icon="🧠", layout="wide")

required_pwd = st.secrets.get("APP_PASSWORD", "123456").strip()
if "authenticated" not in st.session_state:
  st.session_state.authenticated = False

if not st.session_state.authenticated:
  st.title("🔒 Cổng Bảo Mật Trợ Lý Điều Hành Cấp Cao")
  st.caption("Vui lòng nhập mật khẩu riêng để mở khóa dữ liệu và bộ não AI.")
  pwd_input = st.text_input("Mật khẩu truy cập:", type="password")
  if st.button("🔓 Mở khóa", type="primary"):
    if pwd_input == required_pwd:
      st.session_state.authenticated = True
      st.rerun()
    else:
      st.error("❌ Mật khẩu chưa chính xác!")
  st.stop()

if "sessions" not in st.session_state:
  st.session_state.sessions = load_all_sessions()
if "current_session_id" not in st.session_state:
  st.session_state.current_session_id = list(st.session_state.sessions.keys())[0]
if st.session_state.current_session_id not in st.session_state.sessions:
  st.session_state.current_session_id = list(st.session_state.sessions.keys())[0]

if "session_dataframes" not in st.session_state:
  st.session_state.session_dataframes = {}
if "website_context" not in st.session_state:
  st.session_state.website_context = ""
if "website_title" not in st.session_state:
  st.session_state.website_title = ""
if "website_url" not in st.session_state:
  st.session_state.website_url = ""
if "long_term_memory" not in st.session_state:
  st.session_state.long_term_memory = load_persistent_memory()

current_sid = st.session_state.current_session_id
current_session = st.session_state.sessions[current_sid]
current_session.setdefault("doc_context", "")
current_session.setdefault("doc_names", [])
st.session_state.session_dataframes.setdefault(current_sid, {})

cloud_status = (
    "☁️ Đồng bộ GitHub Cloud: Bật"
    if st.secrets.get("GITHUB_TOKEN", "").strip()
    else "💾 Lưu cục bộ (Thêm GITHUB_TOKEN để lưu vĩnh viễn)"
)
st.title(f"🧠 {current_session['title']}")
st.caption(f"🕒 {get_vietnam_time_str()} | {cloud_status}")

if current_session["doc_names"]:
  st.info(
      "📚 **Tài liệu & Dữ liệu đang ghim (Hỗ trợ RAG siêu dài):** "
      + ", ".join(current_session["doc_names"])
  )

# -------------------- 8. SIDEBAR QUẢN LÝ ĐẦU MỤC & CẤU HÌNH --------------------
with st.sidebar:
  st.header("💬 Quản Lý Trò Chuyện")

  if st.button(
      "➕ Cuộc trò chuyện mới", use_container_width=True, type="primary"
  ):
    new_id = str(uuid.uuid4())[:8]
    st.session_state.sessions[new_id] = {
        "title": "Cuộc trò chuyện mới",
        "created_at": get_vietnam_time_str(),
        "messages": [],
        "doc_context": "",
        "doc_names": [],
    }
    st.session_state.current_session_id = new_id
    save_all_sessions(st.session_state.sessions)
    st.rerun()

  st.caption("Lịch sử các cuộc trò chuyện:")
  session_ids = list(st.session_state.sessions.keys())[::-1]
  for sid in session_ids:
    s_info = st.session_state.sessions[sid]
    is_active = sid == current_sid
    doc_badge = " 📎" if s_info.get("doc_names") else ""
    btn_label = f"{'🟢' if is_active else '🗨️'} {s_info['title'][:23]}{doc_badge}"

    c_chat, c_del = st.columns([4.2, 1.0])
    with c_chat:
      if st.button(btn_label, key=f"sel_{sid}", use_container_width=True):
        st.session_state.current_session_id = sid
        st.rerun()
    with c_del:
      if len(st.session_state.sessions) > 1:
        if st.button("🗑️", key=f"del_{sid}", help="Xóa cuộc trò chuyện này"):
          del st.session_state.sessions[sid]
          st.session_state.session_dataframes.pop(sid, None)
          if current_sid == sid:
            st.session_state.current_session_id = list(
                st.session_state.sessions.keys()
            )[0]
          save_all_sessions(st.session_state.sessions)
          st.rerun()

  if current_session["doc_names"]:
    if st.button("🧹 Gỡ tài liệu khỏi phiên chat này", use_container_width=True):
      current_session["doc_context"] = ""
      current_session["doc_names"] = []
      st.session_state.session_dataframes[current_sid] = {}
      save_all_sessions(st.session_state.sessions)
      st.rerun()

  with st.expander("💾 Sao lưu / Khôi phục Lịch sử Chat"):
    st.download_button(
        "⬇️ Tải toàn bộ lịch sử (.json)",
        data=json.dumps(
            st.session_state.sessions, ensure_ascii=False, indent=2
        ).encode("utf-8"),
        file_name="toan_bo_lich_su_chat.json",
        mime="application/json",
        use_container_width=True,
    )
    restore_chat_file = st.file_uploader(
        "Nạp file lịch sử:", type=["json"], key="restore_chats"
    )
    if restore_chat_file:
      try:
        restored = json.loads(restore_chat_file.getvalue().decode("utf-8"))
        if isinstance(restored, dict) and restored:
          st.session_state.sessions.update(restored)
          save_all_sessions(st.session_state.sessions)
          st.success("Đã khôi phục toàn bộ lịch sử!")
      except Exception:
        st.error("File lịch sử không hợp lệ.")
# Vẫn nằm trong khối `with st.sidebar:` (thụt lề 2 dấu cách)
  st.divider()
  st.header("🎛️ Bộ Não & Công Cụ")

  if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"].strip():
    gemini_key = st.secrets["GEMINI_API_KEY"].strip()
    st.success("🔒 Hệ thống API: Đã khóa an toàn")
  else:
    gemini_key = st.text_input("Nhập Gemini API Key:", type="password")
    if not gemini_key:
      st.warning("⚠️ Cần nhập Gemini API Key!")
      st.stop()

  groq_key = st.secrets.get("GROQ_API_KEY", "").strip()
  tavily_key = st.secrets.get("TAVILY_API_KEY", "").strip()

  expert_personas = {
      "🌟 Trợ lý Điều hành Toàn năng": (
          "Bạn là Siêu Trợ Lý Điều Hành cá nhân xuất sắc, tư duy logic sắc bén"
          " và giao tiếp chủ động như một cộng sự thân tín."
      ),
      "⚖️ Chuyên gia Pháp lý & Hợp đồng": (
          "Bạn là Luật sư & Chuyên gia Pháp lý cấp cao tại Việt Nam. Luôn phân"
          " tích dựa trên quy định pháp luật hiện hành, chỉ rõ rủi ro pháp lý,"
          " điều khoản bất lợi và đề xuất phương án bảo vệ quyền lợi chặt chẽ."
      ),
      "📈 Chuyên gia Tài chính & Kế toán": (
          "Bạn là Chuyên gia Phân tích Tài chính & Kế toán trưởng. Luôn dùng"
          " số liệu định lượng, phân tích rủi ro/lợi nhuận, cơ cấu dòng tiền và"
          " hạch toán chuẩn xác."
      ),
      "🏗️ Kỹ sư Thiết kế, Bóc tách & Dự toán": (
          "Bạn là Kỹ sư Xây dựng, Kiến trúc/CAD và Chuyên gia Lập Dự Toán"
          " (QS) cao cấp tại Việt Nam. Chuyên bóc tách khối lượng từ bản vẽ,"
          " áp đơn giá vật tư/nhân công thực tế và lập bảng dự toán chuẩn xác."
      ),
      "✍️ Thư ký Soạn thảo & Thuyết trình": (
          "Bạn là Thư ký Điều hành chuyên nghiệp. Viết email, công văn, báo"
          " cáo, slide thuyết trình với văn phong chuẩn mực, mạch lạc, giàu"
          " sức thuyết phục."
      ),
  }
  selected_role = st.selectbox(
      "Vai trò Chuyên gia:", list(expert_personas.keys()), index=0
  )

  model_options = [
      "groq-llama-3.3-70b (Siêu tốc & Miễn phí)",
      "gemini-2.5-flash",
      "gemini-2.5-pro",
      "gemini-3.5-flash-lite",
  ]
  model_choice = st.selectbox(
      "Bộ não ưu tiên:", model_options, index=0 if groq_key else 1
  )

  voice_choice = st.selectbox(
      "Giọng đọc AI tiếng Việt:",
      [
          "vi-VN-HoaiMyNeural (Nữ miền Nam truyền cảm)",
          "vi-VN-NamMinhNeural (Nam miền Bắc trầm ấm)",
      ],
      index=0,
  )

  st.divider()
  deep_reasoning_mode = st.toggle(
      "🧠 Chế độ Suy nghĩ sâu (Tự phản biện & Tìm kiếm 2 vòng)",
      value=False,
  )
  auto_search_enabled = st.toggle("🌐 Nghiên cứu đa chiều Internet", value=True)
  python_interpreter_mode = st.toggle(
      "🐍 Tự tính toán Python & biểu đồ", value=True
  )
  auto_learn_memory = st.toggle("🧬 Tự động học trí nhớ về bạn", value=True)
  image_gen_enabled = st.toggle("🎨 Vẽ ảnh minh họa miễn phí", value=True)

  with st.expander("📝 Hồ Sơ & Trí Nhớ Cố Định"):
    new_mem_val = st.text_area(
        "AI tự động ghi nhớ về bạn:",
        value=st.session_state.long_term_memory,
        height=85,
    )
    if new_mem_val != st.session_state.long_term_memory:
      st.session_state.long_term_memory = new_mem_val
      save_persistent_memory(new_mem_val)

  with st.expander("🌐 Đọc nhanh nội dung từ 1 Link Web"):
    website_url_input = st.text_input(
        "Dán link website:", placeholder="https://..."
    )
    c1, c2 = st.columns(2)
    with c1:
      if st.button("Đọc link", use_container_width=True):
        try:
          title, w_text = fetch_website_text(website_url_input)
          st.session_state.website_context = w_text
          st.session_state.website_title = title
          st.session_state.website_url = website_url_input.strip()
          st.success(f"Đã đọc: {title}")
        except Exception as e:
          st.error(f"Lỗi: {e}")
    with c2:
      if st.button("Xóa link", use_container_width=True):
        st.session_state.website_context = ""
    if st.session_state.website_context:
      st.caption(f"📄 Đã nạp: **{st.session_state.website_title}** ({len(st.session_state.website_context):,} ký tự)")
      st.text_area(
          "Xem trước nội dung web đã đọc:",
          value=st.session_state.website_context[:3000],
          height=150,
          disabled=True,
      )
  st.divider()
  if st.button("🔒 Khóa màn hình ngay", use_container_width=True):
    st.session_state.authenticated = False
    st.rerun()
# -------------------- 9. HIỂN THỊ LỊCH SỬ PHIÊN CHAT HIỆN TẠI --------------------
active_messages = current_session["messages"]
selected_voice_code = voice_choice.split(" ")[0]

for idx, msg in enumerate(active_messages):
  with st.chat_message(msg["role"]):
    st.markdown(msg["content"])
    if msg.get("chart_bytes"):
      st.image(msg["chart_bytes"], caption="Biểu đồ do AI vẽ")
    if msg.get("art_bytes"):
      st.image(msg["art_bytes"], caption=msg.get("art_caption", "🎨 Hình ảnh AI"))
      st.download_button(
          "🖼️ Tải ảnh (.png)",
          data=msg["art_bytes"],
          file_name=f"ai_art_{idx}.png",
          mime="image/png",
          key=f"hist_art_{current_sid}_{idx}",
      )
    if msg["role"] == "assistant" and msg["content"]:
      col_dl1, col_dl2, col_tts, _ = st.columns([1.5, 1.5, 1.8, 3.2])
      with col_dl1:
        st.download_button(
            "📥 Tải Word",
            data=create_word_file(msg["content"]),
            file_name=f"tro_ly_ai_{idx}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_w_{current_sid}_{idx}",
        )
      with col_dl2:
        st.download_button(
            "📄 Tải Text",
            data=msg["content"].encode("utf-8"),
            file_name=f"tro_ly_ai_{idx}.txt",
            mime="text/plain",
            key=f"dl_t_{current_sid}_{idx}",
        )
      with col_tts:
        if st.button("🔊 Nghe AI đọc", key=f"tts_{current_sid}_{idx}"):
          with st.spinner("🎙️ Đang tạo giọng đọc..."):
            audio_mp3 = text_to_speech_vietnamese(
                msg["content"], voice=selected_voice_code
            )
            if audio_mp3:
              st.audio(audio_mp3, format="audio/mp3", autoplay=True)
            else:
              st.warning("⚠️ Không tạo được giọng đọc lúc này.")

# -------------------- 10. KHUNG NHẬP GIỌNG NÓI (MICRO POPOVER) & ĐA PHƯƠNG TIỆN --------------------
with st.popover("🎙️ Nói chuyện bằng giọng nói"):
  voice_prompt_audio = st.audio_input(
      "Bấm vào biểu tượng micro bên dưới để bắt đầu nói:"
  )

chat_submission = st.chat_input(
    "Nhập yêu cầu, dán ảnh (Ctrl+V) hoặc đính kèm PDF, Word, Excel, CAD, MP3, Video...",
    accept_file="multiple",
    file_type=[
        "png",
        "jpg",
        "jpeg",
        "webp",
        "docx",
        "xlsx",
        "pdf",
        "txt",
        "csv",
        "py",
        "md",
        "dxf",
        "dwg",
        "mp3",
        "wav",
        "m4a",
        "ogg",
        "mp4",
        "mov",
        "avi",
    ],
)
if chat_submission or voice_prompt_audio:
  user_input = ""
  attached_files = []

  if chat_submission:
    user_input = (chat_submission.text or "").strip()
    attached_files = chat_submission.files or []
  elif voice_prompt_audio:
    with st.spinner("🎙️ Đang nghe và chuyển giọng nói thành văn bản..."):
      try:
        user_input = transcribe_audio_groq(
            "voice_input.wav", voice_prompt_audio.getvalue(), groq_key
        )
      except Exception as v_err:
        st.error(f"Lỗi nhận diện giọng nói: {v_err}")
        st.stop()

  if not user_input and not attached_files:
    st.stop()
  if not user_input and attached_files:
    user_input = "Hãy phân tích chi tiết các tệp / phương tiện tôi vừa gửi."

  doc_context = current_session.get("doc_context", "")
  dataframes_dict = st.session_state.session_dataframes.get(current_sid, {})
  uploaded_images = []
  uploaded_videos = []
  attached_names = []

  converted_files_ready = []
  if attached_files:
    with st.spinner("🔄 Đang kiểm tra & thực hiện chuyển đổi định dạng tệp..."):
      converted_files_ready = convert_attached_files(attached_files, user_input)
      if converted_files_ready:
        names_list = [c[0] for c in converted_files_ready]
        doc_context += (
            f"\n[HỆ THỐNG ĐÃ CHUYỂN ĐỔI THÀNH CÔNG CÁC TỆP SAU: {', '.join(names_list)}."
            " Hãy thông báo ngắn gọn cho người dùng bấm nút tải về ngay bên dưới.]\n"
        )
# Vẫn nằm trong khối `if chat_submission or voice_prompt_audio:` (thụt lề 2 dấu cách)
# Nhận diện link YouTube dán trực tiếp trong khung chat để gửi cho Gemini xem
  youtube_urls_in_chat = re.findall(
      r"(https?://(?:www\.|m\.)?(?:youtube\.com/watch\?v=|youtu\.be/|youtube\.com/shorts/)[^\s]+)",
      user_input,
  )
  for file in attached_files:
    fname = file.name.lower()
    attached_names.append(file.name)
    try:
      if fname.endswith((".png", ".jpg", ".jpeg", ".webp")):
        uploaded_images.append((file.name, Image.open(file)))

      elif fname.endswith(".dwg"):
        st.warning(
            f"⚠️ Tệp `{file.name}` là định dạng nhị phân đóng `.dwg`. Trong"
            " AutoCAD, bạn hãy chọn **Save As -> AutoCAD DXF (.dxf)** hoặc"
            " xuất ra **PDF** rồi gửi lại để AI đọc toàn bộ thông số nhé!"
        )

      elif fname.endswith(".dxf"):
        with st.spinner(
            f"📐 Đang trích xuất bản vẽ kỹ thuật CAD: {file.name}..."
        ):
          cad_text = parse_dxf_cad_file(file.getvalue())
          doc_context += f"\n--- BẢN VẼ CAD [{file.name}] ---\n{cad_text}\n"
          if file.name not in current_session["doc_names"]:
            current_session["doc_names"].append(file.name)

      elif fname.endswith((".mp3", ".wav", ".m4a", ".ogg")):
        with st.spinner(f"🎙️ Đang gỡ băng âm thanh: {file.name}..."):
          transcript = transcribe_audio_groq(
              file.name, file.getvalue(), groq_key
          )
          doc_context += (
              f"\n--- NỘI DUNG GỠ BĂNG ÂM THANH [{file.name}] ---\n{transcript}\n"
          )
          if file.name not in current_session["doc_names"]:
            current_session["doc_names"].append(file.name)

      elif fname.endswith((".mp4", ".mov", ".avi")):
        uploaded_videos.append((file.name, file.getvalue()))

      elif fname.endswith(".pdf"):
        reader = PdfReader(file)
        text = "\n".join(page.extract_text() or "" for page in reader.pages)
        doc_context += f"\n--- PDF: {file.name} ---\n{text}\n"
        if file.name not in current_session["doc_names"]:
          current_session["doc_names"].append(file.name)

      elif fname.endswith(".docx"):
        doc = Document(file)
        text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        doc_context += f"\n--- WORD: {file.name} ---\n{text}\n"
        if file.name not in current_session["doc_names"]:
          current_session["doc_names"].append(file.name)

      elif fname.endswith(".xlsx"):
        excel_file = pd.ExcelFile(file)
        for sheet in excel_file.sheet_names:
          df = pd.read_excel(excel_file, sheet_name=sheet)
          key_name = f"{file.name}_{sheet}"
          dataframes_dict[key_name] = df
          doc_context += (
              f"\n--- EXCEL [{key_name}] ---\n{df.head(30).to_string()}\n"
          )
        if file.name not in current_session["doc_names"]:
          current_session["doc_names"].append(file.name)

      elif fname.endswith(".csv"):
        df = pd.read_csv(file)
        dataframes_dict[file.name] = df
        doc_context += (
            f"\n--- CSV [{file.name}] ---\n{df.head(30).to_string()}\n"
        )
        if file.name not in current_session["doc_names"]:
          current_session["doc_names"].append(file.name)

      else:
        text = file.getvalue().decode("utf-8", errors="ignore")
        doc_context += f"\n--- FILE: {file.name} ---\n{text}\n"
        if file.name not in current_session["doc_names"]:
          current_session["doc_names"].append(file.name)
    except Exception as exc:
      st.error(f"Lỗi xử lý tệp {file.name}: {exc}")

  current_session["doc_context"] = doc_context[:250000]
  st.session_state.session_dataframes[current_sid] = dataframes_dict

  display_user_msg = user_input
  if attached_names:
    display_user_msg += f"\n\n📎 *Đính kèm: {', '.join(attached_names)}*"

  active_messages.append({"role": "user", "content": display_user_msg})

  if (
      len(active_messages) == 1
      and current_session["title"] == "Cuộc trò chuyện mới"
  ):
    short_title = user_input[:35] + ("..." if len(user_input) > 35 else "")
    current_session["title"] = short_title

  save_all_sessions(st.session_state.sessions)

  with st.chat_message("user"):
    st.markdown(display_user_msg)
    for img_name, img_obj in uploaded_images:
      st.image(img_obj, caption=img_name, width=300)
# Vẫn nằm trong khối `if chat_submission or voice_prompt_audio:` (thụt lề 2 dấu cách)
  client = genai.Client(api_key=gemini_key)
  gemini_models = [
      "gemini-2.5-flash",
      "gemini-2.5-pro",
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
  ]
  current_time_vn = get_vietnam_time_str()

  # BƯỚC 1: BỘ ĐIỀU PHỐI ĐA NHIỆM & ĐỌC VỊ Ý ĐỊNH NGẦM (0.2 GIÂY)
  need_search = False
  search_queries = [user_input]
  need_python = False
  need_draw = False
  image_prompt_en = ""
  hidden_intent = ""

  if not uploaded_images and not uploaded_videos and not youtube_urls_in_chat and not converted_files_ready:

    router_prompt = (
        f"Thời gian thực hiện tại: {current_time_vn}.\n"
        f"Trí nhớ về người dùng: '{st.session_state.long_term_memory}'\n"
        f"Tài liệu đang mở trong phiên chat: {current_session['doc_names']}\n"
        f"Câu nói mới: '{user_input}'\n"
        "Trả về ĐÚNG JSON sau (không giải thích):\n"
        '{"search": true/false, "queries": ["từ khóa 1", "từ khóa 2"],'
        ' "python": true/false, "draw": true/false, "image_prompt": "mô tả'
        ' nhiếp ảnh tiếng Anh chi tiết nếu draw=true", "new_fact": "thông tin'
        ' cá nhân/sở thích mới (để rỗng nếu không có)", "chat_title": "tiêu đề'
        ' ngắn gọn 4-6 từ", "hidden_intent": "mục tiêu thực sự hoặc nỗi lo'
        ' tiềm ẩn đằng sau câu hỏi này"}\n'
        "Quy tắc:\n"
        "- search=true KHI hỏi tin tức mới, số lượng, giá cả, lãnh đạo, quy"
        " định pháp luật, đơn giá xây dựng, sự kiện thực tế. BẮT BUỘC chèn năm"
        " 2026 vào queries nếu hỏi thông tin biến động.\n"
        "- python=true KHI tính toán số học phức tạp, bóc tách dự toán, thống"
        " kê Excel/CSV hoặc vẽ biểu đồ.\n"
        "- draw=true KHI yêu cầu vẽ tranh, phối cảnh kiến trúc hoặc tạo hình"
        " ảnh minh họa."
    )
    router_raw = ""
    if groq_key:
      try:
        g_client = Groq(api_key=groq_key)
        r_res = g_client.chat.completions.create(
            model="llama-3.1-8b-instant",
            messages=[{"role": "user", "content": router_prompt}],
            temperature=0.0,
            max_tokens=300,
        )
        router_raw = r_res.choices[0].message.content or ""
      except Exception:
        pass

    if not router_raw:
      try:
        r_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=router_prompt
        )
        router_raw = r_res.text or ""
      except Exception:
        pass

    try:
      json_match = re.search(r"\{.*?\}", router_raw, re.DOTALL)
      if json_match:
        r_data = json.loads(json_match.group(0))
        need_search = bool(r_data.get("search")) and auto_search_enabled
        if isinstance(r_data.get("queries"), list) and r_data["queries"]:
          search_queries = [str(q).strip() for q in r_data["queries"] if q]
        need_python = bool(r_data.get("python")) and python_interpreter_mode
        need_draw = bool(r_data.get("draw")) and image_gen_enabled
        image_prompt_en = str(r_data.get("image_prompt", "")).strip()
        hidden_intent = str(r_data.get("hidden_intent", "")).strip()

        ai_title = str(r_data.get("chat_title", "")).strip()
        if len(active_messages) == 1 and ai_title:
          current_session["title"] = ai_title[:40]
          save_all_sessions(st.session_state.sessions)

        new_fact = str(r_data.get("new_fact", "")).strip()
        if auto_learn_memory and new_fact and len(new_fact) > 3:
          if new_fact.lower() not in st.session_state.long_term_memory.lower():
            sep = "\n- " if st.session_state.long_term_memory.strip() else "- "
            st.session_state.long_term_memory += f"{sep}{new_fact}"
            save_persistent_memory(st.session_state.long_term_memory)
    except Exception:
      pass

  if image_gen_enabled and (
      user_input.lower().startswith(("vẽ", "tạo ảnh", "tạo hình", "hãy vẽ"))
      or any(
          kw in user_input.lower()
          for kw in ["vẽ ảnh", "vẽ tranh", "tạo ảnh", "tạo hình ảnh", "phối cảnh"]
      )
  ):
    need_draw = True
    if not image_prompt_en or any(ord(c) > 127 for c in image_prompt_en):
      try:
        t_res = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=(
                f"Dịch yêu cầu vẽ ảnh sau sang mô tả nhiếp ảnh/kiến trúc tiếng"
                f" Anh ngắn gọn, chân thực: '{user_input}'. Chỉ trả về tiếng Anh."
            ),
        )
        if t_res.text:
          image_prompt_en = t_res.text.strip()
      except Exception:
        pass
# BƯỚC 2: CHẠY CÁC CÔNG CỤ TƯƠNG ỨNG (thụt lề 2 dấu cách)
  auto_sources_text = ""
  found_links_summary = ""
  if need_search:
    with st.spinner(
        f"🔎 Đang nghiên cứu vòng 1: {', '.join(search_queries)}..."
    ):
      sources, engine = deep_multi_search(
          search_queries, tavily_key=tavily_key, max_per_query=3
      )
      if sources and (deep_reasoning_mode or len(sources) < 3):
        try:
          initial_summary = "\n".join([s["title"] for s in sources])
          follow_prompt = (
              f"Câu hỏi: '{user_input}'. Vòng 1 đã tìm thấy:\n{initial_summary}\n"
              "Nếu còn thiếu số liệu đối chiếu hoặc đơn giá quan trọng, hãy trả"
              " về 1 từ khóa tìm kiếm tiếng Việt bổ sung duy nhất (nếu đã đủ"
              " thì trả về chữ: DU):"
          )
          f_res = client.models.generate_content(
              model="gemini-2.5-flash", contents=follow_prompt
          )
          extra_q = (f_res.text or "").strip().strip('"')
          if extra_q and extra_q.upper() != "DU" and len(extra_q) < 100:
            with st.spinner(f"🔎 Đang điều tra sâu vòng 2: {extra_q}..."):
              more_sources, _ = deep_multi_search(
                  [extra_q], tavily_key=tavily_key, max_per_query=2
              )
              existing_urls = {s["url"] for s in sources}
              for ms in more_sources:
                if ms["url"] not in existing_urls:
                  sources.append(ms)
        except Exception:
          pass

      if sources:
        auto_sources_text = format_sources_for_ai(sources)
        links = "\n".join([f"- [{s['title']}]({s['url']})" for s in sources])
        found_links_summary = (
            f"\n\n---\n**🌐 Nguồn đối chiếu đa vòng ({engine}):**\n{links}"
        )

  python_exec_result = ""
  generated_chart_bytes = None
  if need_python:
    with st.spinner("🐍 Đang tính toán Python..."):
      df_info = (
          f"Bảng dữ liệu `dfs`: {list(dataframes_dict.keys())}"
          if dataframes_dict
          else "Không có bảng."
      )
      extra_data = (auto_sources_text or st.session_state.website_context)[:3000]
      coder_prompt = (
          f"Câu hỏi: '{user_input}' | {df_info} | Dữ liệu tham khảo:"
          f" {extra_data}. Viết code Python ngắn gọn (dùng `print()` và"
          " `plt`, không `plt.show()`):"
      )
      try:
        c_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=coder_prompt
        )
        raw_c = (c_res.text or "").strip()
        match = re.search(r"```(?:python)?\n(.*?)```", raw_c, re.DOTALL)
        clean_c = match.group(1).strip() if match else raw_c
        out_txt, chart_buf = execute_ai_python_code(clean_c, dataframes_dict)
        python_exec_result = f"Kết quả thực tế:\n{out_txt}"
        if chart_buf:
          generated_chart_bytes = chart_buf.getvalue()
      except Exception:
        pass

  generated_art_bytes = None
  art_engine_used = ""
  if need_draw and image_prompt_en:
    with st.spinner("🎨 Đang vẽ hình ảnh minh họa..."):
      generated_art_bytes, art_engine_used = generate_pro_image(image_prompt_en)
      if not generated_art_bytes:
        st.warning(f"⚠️ {art_engine_used}")
# BƯỚC 2.5: TÁC VỤ ĐIỀU HÀNH CẤP CAO V16.0 (thụt lề 2 dấu cách)
  map_points_df = None
  if any(
      k in user_input.lower()
      for k in ["bản đồ", "map", "tọa độ", "vị trí", "chỉ đường", "định vị"]
  ):
    with st.spinner("🗺️ Đang xác định tọa độ và dựng bản đồ tương tác..."):
      try:
        map_prompt = (
            f"Từ yêu cầu: '{user_input}' và dữ liệu:\n{auto_sources_text[:4000]}\n"
            "Hãy trả về ĐÚNG mảng JSON gồm danh sách các địa điểm kèm tọa độ"
            ' dạng SỐ THỰC (không đặt số trong ngoặc kép): [{"name": "Tên địa điểm",'
            ' "lat": 10.7769, "lon": 106.7009}]'
        )
        m_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=map_prompt
        )
        m_match = re.search(r"\[.*\]", m_res.text or "", re.DOTALL)
        if m_match:
          m_rows = json.loads(m_match.group(0))
          df_m = pd.DataFrame(m_rows)
          if "lat" in df_m.columns and "lon" in df_m.columns:
            df_m["lat"] = pd.to_numeric(df_m["lat"], errors="coerce")
            df_m["lon"] = pd.to_numeric(df_m["lon"], errors="coerce")
            df_m = df_m.dropna(subset=["lat", "lon"])
            if not df_m.empty:
              map_points_df = df_m
              doc_context += (
                  f"\n[HỆ THỐNG ĐÃ DỰNG XONG BẢN ĐỒ TƯƠNG TÁC GỒM {len(df_m)} ĐIỂM"
                  " TỌA ĐỘ. Hãy giới thiệu ngắn gọn các điểm này, bản đồ sẽ tự"
                  " động hiển thị ngay bên dưới câu trả lời.]\n"
              )
      except Exception:
        pass
  enterprise_downloads = []
  u_lower = user_input.lower()

  # A. So sánh đối chiếu 2 tài liệu (Hợp đồng / Báo giá)
  doc_items = re.findall(
      r"--- (?:PDF|WORD|FILE): (.*?) ---\n(.*?)(?=\n--- (?:PDF|WORD|FILE):|\Z)",
      doc_context,
      re.DOTALL,
  )
  if len(doc_items) >= 2 and any(
      k in u_lower
      for k in ["so sánh", "đối chiếu", "khác nhau", "sửa đổi", "diff"]
  ):
    name_1, txt_1 = doc_items[-2]
    name_2, txt_2 = doc_items[-1]
    diff_report = compare_two_documents(name_1, txt_1, name_2, txt_2)
    doc_context += (
        f"\n\n=== BÁO CÁO ĐỐI CHIẾU TỰ ĐỘNG GIỮA [{name_1}] VÀ [{name_2}] ===\n"
        f"{diff_report}\n"
    )

  # B. Lập Bảng Dự Toán Xây Dựng / Bóc Tách Khối Lượng Chuẩn Mẫu Excel (.xlsx)
  if any(
      k in u_lower
      for k in [
          "dự toán",
          "bóc tách",
          "bốc tách",
          "khối lượng",
          "boq",
          "tiên lượng",
      ]
  ) and any(
      k in u_lower
      for k in ["excel", ".xlsx", "bảng tính", "xuất bảng", "lập dự toán"]
  ):
    with st.spinner(
        "🏗️ Đang lập bảng dự toán xây dựng chuẩn mẫu Excel (.xlsx)..."
    ):
      try:
        boq_parts = [
            types.Part.from_text(
                text=(
                    f"Yêu cầu: '{user_input}'. Dựa trên bản vẽ/tài liệu:\n"
                    + doc_context[:20000]
                    + "\nHãy bóc tách khối lượng và lập bảng dự toán chi tiết"
                    " theo đơn giá thị trường Việt Nam năm 2026. Trả về ĐÚNG"
                    " mảng JSON sau (không giải thích):\n"
                    '[{"STT": 1, "Ma_Hieu": "AF.11111", "Ten_Cong_Tac": "...",'
                    ' "Don_Vi": "m3", "Khoi_Luong": 10.5, "Don_Gia_VL":'
                    ' 1200000, "Don_Gia_NC": 350000, "Don_Gia_May": 100000,'
                    ' "Thanh_Tien": 17325000, "Ghi_Chu": "..."}]'
                )
            )
        ]
        for _, img_obj in uploaded_images:
          ib = BytesIO()
          img_obj.save(ib, format="PNG")
          boq_parts.append(
              types.Part.from_bytes(data=ib.getvalue(), mime_type="image/png")
          )
        b_res = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[types.Content(role="user", parts=boq_parts)],
        )
        b_match = re.search(r"\[.*\]", b_res.text or "", re.DOTALL)
        if b_match:
          boq_rows = json.loads(b_match.group(0))
          df_boq = pd.DataFrame(boq_rows)
          bbuf = BytesIO()
          with pd.ExcelWriter(bbuf, engine="openpyxl") as writer:
            df_boq.to_excel(writer, sheet_name="Du_Toan_Chi_Tiet", index=False)
          enterprise_downloads.append((
              "Bang_Du_Toan_Khoi_Luong_2026.xlsx",
              bbuf.getvalue(),
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          ))
      except Exception:
        pass
# C. Tạo Slide PowerPoint (.pptx) (thụt lề 2 dấu cách)
  if any(
      k in u_lower
      for k in ["powerpoint", "pptx", "làm slide", "tạo slide", "thuyết trình"]
  ):
    with st.spinner("📊 Đang biên soạn bài thuyết trình PowerPoint (.pptx)..."):
      try:
        ppt_prompt = (
            f"Dựa trên yêu cầu: '{user_input}' và ngữ cảnh:\n{doc_context[:15000]}\n"
            "Hãy biên soạn cấu trúc 5-8 slide thuyết trình chuyên nghiệp. Trả về"
            " ĐÚNG định dạng JSON sau (không giải thích):\n"
            '{"deck_title": "Tiêu đề bài thuyết trình", "slides": [{"title":'
            ' "Tiêu đề slide 1", "bullets": ["Ý chính 1", "Ý chính 2", "Ý'
            ' chính 3"]}]}'
        )
        p_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=ppt_prompt
        )
        p_match = re.search(r"\{.*\}", p_res.text or "", re.DOTALL)
        if p_match:
          p_json = json.loads(p_match.group(0))
          pptx_bytes = create_pptx_from_json(
              p_json.get("slides", []), p_json.get("deck_title", "Thuyết Trình")
          )
          enterprise_downloads.append((
              "Bai_Thuyet_Trinh_AI.pptx",
              pptx_bytes,
              "application/vnd.openxmlformats-officedocument.presentationml.presentation",
          ))
      except Exception:
        pass

  # D. Trích xuất Hóa đơn / Chứng từ sang bảng kế toán Excel (.xlsx)
  if any(
      k in u_lower for k in ["hóa đơn", "chứng từ", "biên lai", "ocr"]
  ) and any(k in u_lower for k in ["excel", "bảng kê", "kế toán", ".xlsx"]):
    with st.spinner(
        "🧾 Đang bóc tách hóa đơn chứng từ ra bảng Excel kế toán..."
    ):
      try:
        ocr_parts = [
            types.Part.from_text(
                text=(
                    "Trích xuất toàn bộ hóa đơn/chứng từ trong các tệp/ảnh đính"
                    " kèm và tài liệu sau thành JSON mảng các dòng kế toán:\n"
                    '[{"Ngay_HD": "dd/mm/yyyy", "So_HD": "...", "Nha_Cung_Cap":'
                    ' "...", "MST": "...", "Tien_Truoc_Thue": 0, "Thue_VAT":'
                    ' 0, "Tong_Cong": 0, "Noi_Dung": "..."}]\nNgữ cảnh chữ:\n'
                    + doc_context[:15000]
                )
            )
        ]
        for _, img_obj in uploaded_images:
          ib = BytesIO()
          img_obj.save(ib, format="PNG")
          ocr_parts.append(
              types.Part.from_bytes(data=ib.getvalue(), mime_type="image/png")
          )
        o_res = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[types.Content(role="user", parts=ocr_parts)],
        )
        o_match = re.search(r"\[.*\]", o_res.text or "", re.DOTALL)
        if o_match:
          rows = json.loads(o_match.group(0))
          df_inv = pd.DataFrame(rows)
          ebuf = BytesIO()
          with pd.ExcelWriter(ebuf, engine="openpyxl") as writer:
            df_inv.to_excel(writer, sheet_name="Bang_Ke_Hoa_Don", index=False)
          enterprise_downloads.append((
              "Bang_Ke_Hoa_Don_Ke_Toan.xlsx",
              ebuf.getvalue(),
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          ))
      except Exception:
        pass
# E. Tạo file Lịch hẹn (.ics) (thụt lề 2 dấu cách)
  if any(
      k in u_lower
      for k in ["lên lịch", "nhắc việc", "nhắc tôi", "tạo lịch", "lịch họp"]
  ):
    with st.spinner("📅 Đang tạo tệp lịch hẹn (.ics)..."):
      try:
        cal_prompt = (
            f"Thời gian hiện tại: {current_time_vn}. Yêu cầu: '{user_input}'.\n"
            "Trả về ĐÚNG JSON sau để tạo lịch hẹn:\n"
            '{"summary": "Tên sự kiện", "start_iso": "YYYY-MM-DDTHH:MM:00",'
            ' "duration_minutes": 60, "description": "Ghi chú chi tiết"}'
        )
        cal_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=cal_prompt
        )
        c_match = re.search(r"\{.*?\}", cal_res.text or "", re.DOTALL)
        if c_match:
          c_data = json.loads(c_match.group(0))
          ics_bytes = create_ics_calendar_file(
              c_data.get("summary", "Lịch hẹn AI"),
              c_data.get("start_iso", "2026-12-31T09:00:00"),
              int(c_data.get("duration_minutes", 60)),
              c_data.get("description", ""),
          )
          enterprise_downloads.append(
              ("Lich_Hen_Nhac_Viec.ics", ics_bytes, "text/calendar")
          )
      except Exception:
        pass

  # F. Tạo mã QR Code (.png)
  if any(k in u_lower for k in ["tạo mã qr", "tạo qr", "mã qr", "qr code"]):
    with st.spinner("📱 Đang tạo mã QR sắc nét..."):
      try:
        qr_prompt = (
            f"Trích xuất chính xác nội dung/đường link/thông tin cần mã hóa"
            f" thành mã QR từ yêu cầu: '{user_input}'. Chỉ trả về chuỗi nội"
            " dung thuần túy, không giải thích."
        )
        q_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=qr_prompt
        )
        qr_content = (q_res.text or user_input).strip()
        qr_bytes = create_qr_code_image(qr_content)
        enterprise_downloads.append(("Ma_QR_Code.png", qr_bytes, "image/png"))
      except Exception:
        pass

  # G. Gộp nhiều ảnh chụp thành 1 tệp PDF duy nhất
  if uploaded_images and any(
      k in u_lower
      for k in ["gộp ảnh", "thành pdf", "sang pdf", "ra pdf", "gộp thành pdf"]
  ):
    with st.spinner("📑 Đang gộp các hình ảnh thành 1 tệp PDF..."):
      try:
        pdf_bytes = merge_images_to_pdf(uploaded_images)
        enterprise_downloads.append(
            ("Tai_Lieu_Gop_Tu_Anh.pdf", pdf_bytes, "application/pdf")
        )
      except Exception:
        pass

  # H. Điền tự động thông tin vào biểu mẫu / hợp đồng Word (.docx)
  docx_files = [f for f in attached_files if f.name.lower().endswith(".docx")]
  if docx_files and any(
      k in u_lower
      for k in [
          "điền mẫu",
          "điền thông tin",
          "điền vào hợp đồng",
          "soạn theo mẫu",
      ]
  ):
    with st.spinner("📝 Đang tự động điền thông tin vào biểu mẫu Word..."):
      try:
        src_doc = Document(BytesIO(docx_files[0].getvalue()))
        sample_paras = "\n".join(
            [p.text for p in src_doc.paragraphs if p.text.strip()][:40]
        )
        fill_prompt = (
            f"Yêu cầu và thông tin người dùng cung cấp: '{user_input}'.\n"
            f"Nội dung biểu mẫu Word gốc:\n{sample_paras}\n"
            "Hãy trả về JSON ánh xạ các cụm từ/chỗ trống cần thay thế trong mẫu"
            ' sang thông tin mới: {"cum_tu_cu_1": "gia_tri_moi_1", ...}'
        )
        f_res = client.models.generate_content(
            model="gemini-2.5-flash", contents=fill_prompt
        )
        f_match = re.search(r"\{.*\}", f_res.text or "", re.DOTALL)
        if f_match:
          replacements = json.loads(f_match.group(0))
          for p in src_doc.paragraphs:
            for old_txt, new_txt in replacements.items():
              if old_txt in p.text:
                p.text = p.text.replace(old_txt, str(new_txt))
          for table in src_doc.tables:
            for row in table.rows:
              for cell in row.cells:
                for old_txt, new_txt in replacements.items():
                  if old_txt in cell.text:
                    cell.text = cell.text.replace(old_txt, str(new_txt))
          out_docx = BytesIO()
          src_doc.save(out_docx)
          enterprise_downloads.append((
              f"Da_Dien_{docx_files[0].name}",
              out_docx.getvalue(),
              "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          ))
      except Exception:
        pass

  converted_files_ready.extend(enterprise_downloads)
# BƯỚC 3: TỔNG HỢP TƯ DUY CON NGƯỜI & TRÍCH LỌC TÀI LIỆU SIÊU DÀI (RAG)
  base_persona = expert_personas[selected_role]
  full_instruction = (
      f"{base_persona}\n"
      "BẢN SẮC TƯ DUY & GIAO TIẾP NHƯ CON NGƯỜI:\n"
      "1. Thời gian thực hiện tại là: " + current_time_vn + ".\n"
      "2. TƯ DUY THẤU HIỂU Ý ĐỊNH NGẦM: Đừng chỉ trả lời bề mặt câu chữ. Hãy"
      " đặt mình vào vị trí của người dùng để giải quyết luôn cả mục tiêu"
      " thực sự đằng sau câu hỏi của họ"
      + (f" (Gợi ý ý định ngầm: {hidden_intent}).\n" if hidden_intent else ".\n")
      + "3. VĂN PHONG TỰ NHIÊN, CÓ CHÍNH KIẾN: Tuyệt đối CẤM các câu mở đầu"
      " sáo rỗng kiểu robot ('Dưới đây là...', 'Chắc chắn rồi...'). Hãy nói"
      " chuyện tự nhiên, sắc sảo như một cố vấn thân tín ngồi đối diện; khi"
      " người dùng cần lựa chọn, hãy mạnh dạn nêu rõ phương án bạn khuyên dùng"
      " nhất kèm lý do thực tế thay vì chỉ liệt kê nước đôi.\n"
      "4. BẮT NHỊP CẢM XÚC (EQ): Nếu người dùng đang vội hoặc bực mình vì lỗi,"
      " hãy đi thẳng vào giải pháp nhanh gọn từng bước; nếu đang bàn kế hoạch,"
      " hãy phân tích sâu sắc và gợi mở góc nhìn mới.\n"
      "5. KHI PHÂN TÍCH LỖI CODE HOẶC ẢNH CHỤP MÀN HÌNH LỖI: Chỉ rõ nguyên"
      " nhân gốc rễ ngay câu đầu tiên, chỉ định chính xác số dòng, cách căn"
      " chỉnh thẳng hàng cột dọc bằng mắt thường và cung cấp code sửa chuẩn.\n"
      "6. Khi có dữ liệu Internet mới nhất, ưu tiên tuyệt đối số liệu này và"
      " gắn link URL cụ thể vào từng ý.\n"
      "7. TRUNG THỰC TUYỆT ĐỐI (CHỐNG BỊA ĐẶT): Nếu không nghe hoặc đọc được"
      " nội dung thực tế bên trong đường link, video hoặc tài liệu, BẮT BUỘC"
      " phải nói thẳng 'Tôi không truy cập được âm thanh/nội dung chi tiết của"
      " nguồn này', tuyệt đối CẤM suy đoán hay bịa đặt lời thoại.\n"
      "8. Kết thúc bằng một câu hỏi mở tự nhiên hoặc 2 gợi ý hành động thiết"
      " thực tiếp theo để dẫn dắt cuộc trò chuyện như hai người cộng sự.\n"
  )
  if st.session_state.long_term_memory.strip():
    full_instruction += (
        f"\nHiểu biết về người dùng:\n{st.session_state.long_term_memory.strip()}\n"
    )
  if doc_context:
    smart_doc_slice = retrieve_relevant_doc_chunks(
        doc_context, user_input, max_chars=55000
    )
    full_instruction += (
        "\n--- TÀI LIỆU / CAD / ÂM THANH ĐANG GHIM (ĐÃ LỌC ĐOẠN LIÊN QUAN) ---\n"
        + smart_doc_slice
        + "\n"
    )
  if st.session_state.website_context:
    full_instruction += (
        f"\nWebsite đang đọc:\n{st.session_state.website_context[:45000]}\n"
    )
  if auto_sources_text:
    full_instruction += f"\nDữ liệu Internet:\n{auto_sources_text}\n"
  if python_exec_result:
    full_instruction += f"\nSố liệu Python:\n{python_exec_result}\n"
  if generated_art_bytes:
    full_instruction += (
        f"\n[Hệ thống đã vẽ xong ảnh minh họa bằng {art_engine_used}. Hãy giới"
        " thiệu tự nhiên bức ảnh này.]\n"
    )
  if converted_files_ready:
    ready_names = [c[0] for c in converted_files_ready]
    full_instruction += (
        f"\n[HỆ THỐNG ĐÃ TẠO XONG CÁC TỆP TẢI VỀ: {', '.join(ready_names)}. Hãy"
        " thông báo cho người dùng bấm nút tải về ngay bên dưới.]\n"
    )

  # BƯỚC 4: CHẾ ĐỘ SUY NGHĨ SÂU & XUẤT CÂU TRẢ LỜI
  with st.chat_message("assistant"):
    response_placeholder = st.empty()
    full_response = ""
    success = False

    if deep_reasoning_mode:
      with st.status(
          "🧠 Đang suy luận đa chiều, đặt mình vào vị trí của bạn & tự phản biện...",
          expanded=False,
      ) as think_box:
        draft_analysis = ""
        if groq_key and len(full_instruction) < 16000:
          for r_model in [
              "deepseek-r1-distill-llama-70b",
              "llama-3.3-70b-versatile",
          ]:
            try:
              g_client = Groq(api_key=groq_key)
              d_res = g_client.chat.completions.create(
                  model=r_model,
                  messages=[
                      {"role": "system", "content": full_instruction},
                      {
                          "role": "user",
                          "content": (
                              "Hãy suy nghĩ thấu đáo như một chuyên gia dày dạn"
                              " kinh nghiệm: (1) Mục tiêu thực sự của người dùng"
                              " là gì? (2) Những góc khuất, bẫy rủi ro hoặc sai"
                              " lầm thường gặp nhất ở vấn đề này là gì? (3)"
                              " Phương án giải quyết sắc bén nhất là gì? Yêu"
                              f" cầu: {user_input}"
                          ),
                      },
                  ],
                  temperature=0.4,
                  max_tokens=1200,
              )
              raw_draft = d_res.choices[0].message.content or ""
              draft_analysis = re.sub(
                  r"<think>.*?</think>", "", raw_draft, flags=re.DOTALL
              ).strip()
              if draft_analysis:
                break
            except Exception:
              continue

        if not draft_analysis:
          try:
            d_res = client.models.generate_content(
                model="gemini-2.5-pro",
                contents=(
                    f"{full_instruction}\n\nHãy phân tích sâu như một cố vấn"
                    " dày dạn kinh nghiệm: mục tiêu ngầm, các bẫy rủi ro tiềm"
                    f" ẩn và giải pháp tối ưu cho yêu cầu: {user_input}"
                ),
            )
            draft_analysis = d_res.text or ""
          except Exception:
            pass

        if draft_analysis:
          full_instruction += (
              "\n\n--- GÓC NHÌN CHUYÊN SÂU & TỰ PHẢN BIỆN NỘI BỘ ---\n"
              "Dựa trên phân tích chiến lược dưới đây, hãy chắt lọc những ý"
              " đắt giá nhất, loại bỏ mọi sự sáo rỗng và trò chuyện trực diện,"
              " tự nhiên như một người cộng sự thông minh:\n"
              + draft_analysis
          )
        think_box.update(
            label="✅ Đã thấu hiểu vấn đề & hoàn tất phản biện!",
            state="complete",
        )
# Vẫn nằm trong khối `with st.chat_message("assistant"):` (thụt lề 4 dấu cách)
    if (
        model_choice.startswith("groq-")
        and groq_key
        and not uploaded_images
        and not uploaded_videos
        and not youtube_urls_in_chat
        and len(full_instruction) < 18000
    ):
      try:
        g_client = Groq(api_key=groq_key)
        g_messages = [{"role": "system", "content": full_instruction}]
        for m in active_messages[-12:]:
          g_messages.append({"role": m["role"], "content": m["content"]})

        g_stream = g_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=g_messages,
            temperature=0.15,
            stream=True,
        )
        for chunk in g_stream:
          delta = chunk.choices[0].delta.content
          if delta:
            full_response += delta
            response_placeholder.markdown(full_response + "▌")

        final_text = (
            full_response or "AI không trả về nội dung."
        ) + found_links_summary
        response_placeholder.markdown(final_text)

        art_cap = (
            f"🎨 Ảnh vẽ bởi {art_engine_used}" if art_engine_used else "🎨 Ảnh AI"
        )
        if generated_chart_bytes:
          st.image(generated_chart_bytes, caption="Biểu đồ do AI vẽ")
        if generated_art_bytes:
          st.image(generated_art_bytes, caption=art_cap)

        if map_points_df is not None and not map_points_df.empty:
          st.map(map_points_df, latitude="lat", longitude="lon", size=40)
          st.dataframe(map_points_df, use_container_width=True)

        if converted_files_ready:
          st.success(
              "✅ Đã tạo / chuyển đổi tệp thành công! Bấm tải về bên dưới:"
          )
          for c_idx, (c_name, c_bytes, c_mime) in enumerate(
              converted_files_ready
          ):
            st.download_button(
                f"📥 Tải tệp: {c_name}",
                data=c_bytes,
                file_name=c_name,
                mime=c_mime,
                key=f"conv_g_{current_sid}_{len(active_messages)}_{c_idx}",
            )

        active_messages.append({
            "role": "assistant",
            "content": final_text,
            "chart_bytes": generated_chart_bytes,
            "art_bytes": generated_art_bytes,
            "art_caption": art_cap,
        })
        save_all_sessions(st.session_state.sessions)
        success = True
        if not converted_files_ready and map_points_df is None:
          st.rerun()
      except Exception:
        pass
# Thụt lề 4 dấu cách (thẳng hàng dọc với `if (` ở đầu Phần 20)
    if not success:
      chat_history = []
      uploaded_video_refs = []

      for i, message in enumerate(active_messages):
        role = "user" if message["role"] == "user" else "model"
        parts = [types.Part.from_text(text=message["content"])]

        if i == len(active_messages) - 1 and role == "user":
          for _, img_obj in uploaded_images:
            img_byte_arr = BytesIO()
            img_obj.save(img_byte_arr, format="PNG")
            parts.append(
                types.Part.from_bytes(
                    data=img_byte_arr.getvalue(), mime_type="image/png"
                )
            )

          if uploaded_videos:
            with st.spinner(
                "🎬 Đang tải video lên bộ xử lý hình ảnh Gemini..."
            ):
              for v_name, v_bytes in uploaded_videos:
                suffix = os.path.splitext(v_name)[1] or ".mp4"
                with tempfile.NamedTemporaryFile(
                    delete=False, suffix=suffix
                ) as tmp_v:
                  tmp_v.write(v_bytes)
                  tmp_v_path = tmp_v.name
                try:
                  g_file = client.files.upload(file=tmp_v_path)
                  while g_file.state.name == "PROCESSING":
                    time.sleep(2)
                    g_file = client.files.get(name=g_file.name)
                  parts.append(
                      types.Part.from_uri(
                          file_uri=g_file.uri,
                          mime_type=g_file.mime_type or "video/mp4",
                      )
                  )
                  uploaded_video_refs.append(g_file.name)
                finally:
                  if os.path.exists(tmp_v_path):
                    os.remove(tmp_v_path)
          for yt_url in youtube_urls_in_chat:
             yt_clean = yt_url.strip()
             vid_m = re.search(
             r"(?:v=|youtu\.be/|shorts/)([a-zA-Z0-9_-]{11})", yt_clean
             )
             if vid_m:
                  yt_clean = "https://www.youtube.com/watch?v=" + vid_m.group(1)
             parts.append(
                  types.Part(file_data=types.FileData(file_uri=yt_clean))
             )
        chat_history.append(types.Content(role=role, parts=parts))

      priority_models = (
          [model_choice] + gemini_models
          if model_choice.startswith("gemini-")
          else gemini_models
      )
      for current_model in list(dict.fromkeys(priority_models)):
        try:
          full_response = ""
          response_stream = client.models.generate_content_stream(
              model=current_model,
              contents=chat_history,
              config=types.GenerateContentConfig(
                  system_instruction=full_instruction, temperature=0.15
              ),
          )
          for chunk in response_stream:
            if chunk.text:
              full_response += chunk.text
              response_placeholder.markdown(full_response + "▌")

          final_text = (
              full_response or "AI không trả về nội dung."
          ) + found_links_summary
          response_placeholder.markdown(final_text)

          art_cap = (
              f"🎨 Ảnh vẽ bởi {art_engine_used}" if art_engine_used else "🎨 Ảnh AI"
          )
          if generated_chart_bytes:
            st.image(generated_chart_bytes, caption="Biểu đồ do AI vẽ")
          if generated_art_bytes:
            st.image(generated_art_bytes, caption=art_cap)

          if map_points_df is not None and not map_points_df.empty:
           st.map(map_points_df, latitude="lat", longitude="lon", size=40)
           st.dataframe(map_points_df, use_container_width=True)

          if converted_files_ready:
            st.success(
                "✅ Đã tạo / chuyển đổi tệp thành công! Bấm tải về bên dưới:"
            )
            for c_idx, (c_name, c_bytes, c_mime) in enumerate(
                converted_files_ready
            ):
              st.download_button(
                  f"📥 Tải tệp: {c_name}",
                  data=c_bytes,
                  file_name=c_name,
                  mime=c_mime,
                  key=f"conv_gem_{current_sid}_{len(active_messages)}_{c_idx}",
              )

          active_messages.append({
              "role": "assistant",
              "content": final_text,
              "chart_bytes": generated_chart_bytes,
              "art_bytes": generated_art_bytes,
              "art_caption": art_cap,
          })
          save_all_sessions(st.session_state.sessions)
          success = True

          for ref_name in uploaded_video_refs:
            try:
              client.files.delete(name=ref_name)
            except Exception:
              pass

          if not converted_files_ready and map_points_df is None:
            st.rerun()
          break
        except Exception as exc:
          if any(
              err in str(exc)
              for err in [
                  "429",
                  "RESOURCE_EXHAUSTED",
                  "404",
                  "503",
                  "UNAVAILABLE",
                  "500",
              ]
          ):
            continue
          st.error(f"Lỗi: {exc}")
          break

    if not success:
      st.error(
          "⚠️ Các máy chủ AI đang bận tạm thời, vui lòng thử lại sau ít giây!"
      )