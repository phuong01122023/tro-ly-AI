import contextlib
from datetime import datetime, timedelta, timezone
from io import BytesIO, StringIO
import ipaddress
import json
import re
import socket
from urllib.parse import quote, urljoin, urlparse

from bs4 import BeautifulSoup
from ddgs import DDGS
from docx import Document
from google import genai
from google.genai import types
from groq import Groq
import matplotlib.pyplot as plt
from openai import OpenAI
import openpyxl
import pandas as pd
from PIL import Image
from pypdf import PdfReader
import requests
import streamlit as st
from tavily import TavilyClient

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

# -------------------- 2. ĐỌC WEBSITE AN TOÀN --------------------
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
  headers = {
      "User-Agent": "Mozilla/5.0 (compatible; TurboAIAssistant/7.0)",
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
      return title or current_url, page_text[:35000]
  raise ValueError("Chuyển hướng quá nhiều lần.")
# -------------------- 3. TÌM KIẾM, XUẤT WORD, PYTHON & TẠO ẢNH ĐẲNG CẤP CAO --------------------
def fast_search_internet(
    query: str, tavily_key: str = "", max_results: int = 4
) -> tuple[list[dict], str]:
  if not query.strip():
    return [], ""
  if tavily_key.strip():
    try:
      tavily = TavilyClient(api_key=tavily_key.strip())
      res = tavily.search(
          query=query.strip(),
          search_depth="advanced",
          max_results=max_results,
      )
      sources = [
          {
              "title": item.get("title", "Nguồn tin").strip(),
              "url": item.get("url", "").strip(),
              "content": item.get("content", "")[:1800],
          }
          for item in res.get("results", [])
      ]
      if sources:
        return sources, "Tavily Search"
    except Exception:
      pass

  results = DDGS().text(query.strip(), region="vn-vi", max_results=max_results)
  sources = []
  for item in results or []:
    url = item.get("href") or item.get("url")
    snippet = (item.get("body") or item.get("snippet") or "").strip()
    if url and snippet:
      sources.append({
          "title": (item.get("title") or "Nguồn web").strip(),
          "url": url,
          "content": snippet,
      })
  return sources, "DuckDuckGo"

def format_sources_for_ai(sources: list[dict]) -> str:
  return "\n\n".join([
      f"[NGUỒN {i}] {s['title']}\nURL: {s['url']}\nNội dung: {s['content']}"
      for i, s in enumerate(sources, start=1)
  ])

def create_word_file(content: str) -> bytes:
  doc = Document()
  doc.add_heading("Báo Cáo Từ Trợ Lý AI", level=1)
  doc.add_paragraph(f"Thời gian: {get_vietnam_time_str()}")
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
def generate_pro_image(
    prompt_en: str, gemini_api_key: str = "", together_api_key: str = ""
) -> tuple[bytes | None, str]:
  """Tạo hình ảnh chân thực sắc nét cao bằng mô hình Flux qua Pollinations AI."""
  # Nếu prompt còn tiếng Việt hoặc quá ngắn, tự động mở rộng mô tả nhiếp ảnh chuyên nghiệp
  clean_prompt = re.sub(r"[^\w\s,.-]", "", prompt_en).strip()
  if not clean_prompt or any(ord(c) > 127 for c in clean_prompt):
    clean_prompt = (
        "portrait of a graceful young Vietnamese woman wearing a traditional"
        " white silk ao dai, soft golden hour sunlight, serene rural landscape"
        " background, natural facial features, detailed eyes"
    )

  enhanced_prompt = (
      f"{clean_prompt}, shot on Sony A7R IV, 85mm lens, f/1.8, raw photo,"
      " hyperrealistic, sharp focus on face, natural skin texture, cinematic"
      " lighting, 8k uhd"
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

  # Chỉ dùng 'flux' (chất lượng cao nhất) và thử lại 2 lần nếu mạng chậm
  for attempt in range(2):
    try:
      full_url = (
          f"{base_url}?model=flux&width=1024&height=1024"
          f"&seed={seed + attempt}&nologo=true&enhance=true"
      )
      res = requests.get(full_url, headers=headers, timeout=60)
      if res.status_code == 200 and len(res.content) > 15000:
        return res.content, "Flux Realism AI (1024x1024)"
    except Exception:
      continue

  return (
      None,
      "Máy chủ Flux chất lượng cao đang bận, bạn hãy thử bấm gửi lại sau 30"
      " giây!",
  )
  # 2. Dự phòng bằng Pollinations AI
  try:
    encoded_prompt = quote(enhanced_prompt)
    seed = int(datetime.now().timestamp())
    img_url = f"https://pollinations.ai{encoded_prompt}?width=1024&height=1024&seed={seed}&nologo=true"
    res = requests.get(img_url, headers={"User-Agent": "Mozilla/5.0"}, timeout=45)
    if res.status_code == 200 and "image" in res.headers.get("Content-Type", ""):
      return res.content, "Pollinations AI"
  except Exception:
    pass

  return None, "Chưa cấu hình HF_API_KEY hoặc máy chủ ảnh đang quá tải"

# -------------------- 4. GIAO DIỆN CHÍNH --------------------
st.set_page_config(page_title="Trợ Lý AI Toàn Năng V7.0", page_icon="🎨", layout="wide")
st.title("🎨 Trợ Lý AI Toàn Năng V7.0 (Siêu Tốc • Vẽ Ảnh Imagen 3 • Tự Học)")
st.caption(f"🕒 {get_vietnam_time_str()}")

if "messages" not in st.session_state:
  st.session_state.messages = []
if "website_context" not in st.session_state:
  st.session_state.website_context = ""
if "website_title" not in st.session_state:
  st.session_state.website_title = ""
if "website_url" not in st.session_state:
  st.session_state.website_url = ""
if "long_term_memory" not in st.session_state:
  st.session_state.long_term_memory = ""

# -------------------- 5. SIDEBAR --------------------
with st.sidebar:
  st.header("🚀 Trung Tâm Điều Khiển")

  if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"].strip():
    gemini_key = st.secrets["GEMINI_API_KEY"].strip()
    st.success("🔒 Gemini & Imagen 3: Sẵn sàng")
    if st.checkbox("Đổi Gemini Key"):
      custom_g = st.text_input("Gemini Key mới:", type="password")
      if custom_g.strip():
        gemini_key = custom_g.strip()
  else:
    gemini_key = st.text_input("Nhập Gemini API Key:", type="password")
    if not gemini_key:
      st.warning("⚠️ Cần nhập Gemini API Key!")
      st.stop()

  groq_key = st.secrets.get("GROQ_API_KEY", "").strip()
  tavily_key = st.secrets.get("TAVILY_API_KEY", "").strip()
  openai_key = st.secrets.get("OPENAI_API_KEY", "").strip()
  hf_key = st.secrets.get("HF_API_KEY", "").strip()


  with st.expander("🔑 Trạng thái Kết Nối API", expanded=False):
    st.write(f"- Groq Siêu Tốc: {'✅ Đã nối' if groq_key else '⚠️ Chưa có'}")
    st.write(f"- Tavily Search: {'✅ Đã nối' if tavily_key else '⚠️ Chưa có'}")
    st.write(f"- Vẽ ảnh Imagen 3 / Flux: ✅ Sẵn sàng")
    st.write(f"- ChatGPT (OpenAI): {'✅ Đã nối' if openai_key else '⚠️ Chưa nạp tiền'}")

  model_options = [
      "groq-llama-3.3-70b (Siêu tốc & Miễn phí)",
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
      "gemini-3.6-flash",
      "gpt-4o-mini (ChatGPT - Cần nạp tiền)",
  ]
  model_choice = st.selectbox(
      "Bộ não AI ưu tiên:",
      model_options,
      index=0 if groq_key else 1,
  )

  st.divider()
  st.subheader("🧠 Trí Thông Minh Chủ Động")
  auto_learn_memory = st.toggle("🧬 Tự động học & ghi nhớ thông tin", value=True)
  auto_search_enabled = st.toggle("🌐 Tự động tra cứu tin tức mới", value=True)
  python_interpreter_mode = st.toggle("🐍 Tự động tính toán & vẽ biểu đồ", value=True)
  image_gen_enabled = st.toggle("🎨 Tự động vẽ hình ảnh nghệ thuật", value=True)

  st.divider()
  st.subheader("📝 Hồ Sơ & Trí Nhớ Cố Định")
  st.session_state.long_term_memory = st.text_area(
      "Những điều AI đã nhớ về bạn:",
      value=st.session_state.long_term_memory,
      placeholder="AI sẽ tự điền vào đây hoặc bạn có thể nhập trực tiếp...",
      height=85,
  )
  col_m1, col_m2 = st.columns(2)
  with col_m1:
    st.download_button(
        "💾 Lưu",
        data=json.dumps(
            {"memory": st.session_state.long_term_memory}, ensure_ascii=False
        ).encode("utf-8"),
        file_name="tri_nho_ai.json",
        mime="application/json",
        use_container_width=True,
    )
  with col_m2:
    mem_file = st.file_uploader(
        "Nạp", type=["json"], label_visibility="collapsed"
    )
    if mem_file:
      try:
        st.session_state.long_term_memory = json.loads(
            mem_file.getvalue().decode("utf-8")
        ).get("memory", "")
        st.success("Đã nạp!")
      except Exception:
        pass

  with st.expander("🛠️ Luật chơi Giao tiếp"):
    system_prompt = st.text_area(
        "Vai trò AI:",
        value=(
            "Bạn là Trợ lý AI thông minh sắc sảo, phản xạ cực nhanh, trả lời đi"
            " thẳng vào trọng tâm và súc tích.\n"
            "QUY TẮC:\n"
            "1. Dùng gạch đầu dòng rõ ràng, ngắn gọn. Nếu có dữ liệu Internet,"
            " gắn link URL cụ thể vào từng ý.\n"
            "2. Cuối mỗi câu trả lời, luôn thêm mục ngắn '💡 Gợi ý tiếp theo:'"
            " để hỏi lại làm rõ nhu cầu hoặc đề xuất 2 bước tiếp theo thiết thực."
        ),
        height=135,
    )

  st.divider()
  st.subheader("📁 Nạp Tài Liệu & Ảnh")
  uploaded_files = st.file_uploader(
      "Ảnh, Word, Excel, CSV, PDF, Code:",
      type=[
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
      ],
      accept_multiple_files=True,
  )

  doc_context = ""
  uploaded_images = []
  dataframes_dict = {}

  if uploaded_files:
    for file in uploaded_files:
      fname = file.name.lower()
      try:
        if fname.endswith((".png", ".jpg", ".jpeg", ".webp")):
          uploaded_images.append((file.name, Image.open(file)))
        elif fname.endswith(".pdf"):
          reader = PdfReader(file)
          text = "\n".join(page.extract_text() or "" for page in reader.pages)
          doc_context += f"\n--- PDF: {file.name} ---\n{text}\n"
        elif fname.endswith(".docx"):
          doc = Document(file)
          text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
          doc_context += f"\n--- WORD: {file.name} ---\n{text}\n"
        elif fname.endswith(".xlsx"):
          excel_file = pd.ExcelFile(file)
          for sheet in excel_file.sheet_names:
            df = pd.read_excel(excel_file, sheet_name=sheet)
            key_name = f"{file.name}_{sheet}"
            dataframes_dict[key_name] = df
            doc_context += (
                f"\n--- EXCEL [{key_name}] ---\n{df.head(25).to_string()}\n"
            )
        elif fname.endswith(".csv"):
          df = pd.read_csv(file)
          dataframes_dict[file.name] = df
          doc_context += (
              f"\n--- CSV [{file.name}] ---\n{df.head(25).to_string()}\n"
          )
        else:
          text = file.getvalue().decode("utf-8", errors="ignore")
          doc_context += f"\n--- FILE: {file.name} ---\n{text}\n"
      except Exception as exc:
        st.error(f"Lỗi file {file.name}: {exc}")

    if doc_context:
      st.success(f"📄 Đã nạp ({len(doc_context):,} ký tự)")
    if uploaded_images:
      st.success(f"🖼️ Đã nạp {len(uploaded_images)} ảnh")

  st.divider()
  website_url_input = st.text_input("🌐 Đọc nhanh 1 Link:", placeholder="https://...")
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

  if st.button("🗑️ Xóa lịch sử chat", use_container_width=True):
    st.session_state.messages = []
    st.rerun()
# -------------------- 6. HIỂN THỊ LỊCH SỬ --------------------
for idx, msg in enumerate(st.session_state.messages):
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
          key=f"hist_art_{idx}",
      )
    if msg["role"] == "assistant" and msg["content"]:
      col_dl1, col_dl2, _ = st.columns([1.6, 1.6, 4.8])
      with col_dl1:
        st.download_button(
            "📥 Tải Word",
            data=create_word_file(msg["content"]),
            file_name=f"tro_ly_ai_{idx}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_w_{idx}",
        )
      with col_dl2:
        st.download_button(
            "📄 Tải Text",
            data=msg["content"].encode("utf-8"),
            file_name=f"tro_ly_ai_{idx}.txt",
            mime="text/plain",
            key=f"dl_t_{idx}",
        )

# -------------------- 7. XỬ LÝ PHẢN XẠ TURBO & TẠO ẢNH --------------------
if user_input := st.chat_input("Hỏi tin tức, phân tích số liệu hoặc yêu cầu vẽ ảnh..."):
  st.session_state.messages.append({"role": "user", "content": user_input})
  with st.chat_message("user"):
    st.markdown(user_input)

  client = genai.Client(api_key=gemini_key)
  gemini_models = [
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
      "gemini-3.6-flash",
      "gemini-3.8-flash",
  ]

  # BƯỚC 1: BỘ ĐIỀU PHỐI 0.2 GIÂY
  need_search = False
  search_kw = user_input.strip()
  need_python = False
  need_draw = False
  image_prompt_en = ""

  if not uploaded_images:
    router_prompt = (
        f"Thời gian: {get_vietnam_time_str()}.\n"
        f"Trí nhớ hiện có: '{st.session_state.long_term_memory}'\n"
        f"Câu nói mới của người dùng: '{user_input}'\n"
        "Trả về ĐÚNG JSON sau (không giải thích):\n"
        '{"search": true/false, "keyword": "từ khóa tìm kiếm nếu search=true",'
        ' "python": true/false, "draw": true/false, "image_prompt": "mô tả chi'
        ' tiết bức ảnh bằng tiếng Anh nếu draw=true", "new_fact": "thông tin cá'
        ' nhân/sở thích mới rút ra (để rỗng nếu không có)"}\n'
        "Quy tắc:\n"
        "- search=true KHI hỏi tin tức mới, số lượng, giá cả, lãnh đạo, sự"
        " kiện thực tế.\n"
        "- python=true KHI tính toán số học phức tạp, thống kê Excel/CSV hoặc"
        " vẽ biểu đồ dữ liệu.\n"
        "- draw=true KHI người dùng yêu cầu vẽ tranh, tạo hình ảnh, thiết kế"
        " poster/logo/minh họa."
    )
    router_raw = ""
    if groq_key:
      try:
        g_client = Groq(api_key=groq_key)
        r_res = g_client.chat.completions.create(
            model="llama-3.1-8b-instant",
            messages=[{"role": "user", "content": router_prompt}],
            temperature=0.0,
            max_tokens=200,
        )
        router_raw = r_res.choices[0].message.content or ""
      except Exception:
        pass

    if not router_raw:
      try:
        r_res = client.models.generate_content(
            model="gemini-3.5-flash-lite", contents=router_prompt
        )
        router_raw = r_res.text or ""
      except Exception:
        pass

    try:
      json_match = re.search(r"\{.*?\}", router_raw, re.DOTALL)
      if json_match:
        r_data = json.loads(json_match.group(0))
        need_search = bool(r_data.get("search")) and auto_search_enabled
        if r_data.get("keyword"):
          search_kw = str(r_data["keyword"]).strip()
        need_python = bool(r_data.get("python")) and python_interpreter_mode
        need_draw = bool(r_data.get("draw")) and image_gen_enabled
        image_prompt_en = str(r_data.get("image_prompt", "")).strip()
        new_fact = str(r_data.get("new_fact", "")).strip()
        if auto_learn_memory and new_fact and len(new_fact) > 3:
          if new_fact.lower() not in st.session_state.long_term_memory.lower():
            sep = "\n- " if st.session_state.long_term_memory.strip() else "- "
            st.session_state.long_term_memory += f"{sep}{new_fact}"
    except Exception:
      pass
    if image_gen_enabled and (
      user_input.strip().lower().startswith(("vẽ", "tạo ảnh", "tạo hình", "hãy vẽ"))
      or any(kw in user_input.lower() for kw in ["vẽ ảnh", "vẽ tranh", "tạo ảnh", "tạo hình ảnh"])
  ):
      need_draw = True
      if not image_prompt_en:
          image_prompt_en = user_input

  # BƯỚC 2: CHẠY CÁC CÔNG CỤ TƯƠNG ỨNG
  auto_sources_text = ""
  found_links_summary = ""
  if need_search:
    if "2025" not in search_kw and "2026" not in search_kw:
      search_kw = f"{search_kw} mới nhất 2026"
    with st.spinner(f"🔎 Đang tra cứu: '{search_kw}'..."):
      sources, engine = fast_search_internet(
          search_kw, tavily_key=tavily_key, max_results=4
      )
      if sources:
        auto_sources_text = format_sources_for_ai(sources)
        links = "\n".join([f"- [{s['title']}]({s['url']})" for s in sources])
        found_links_summary = f"\n\n---\n**🌐 Nguồn ({engine}):**\n{links}"

  python_exec_result = ""
  generated_chart_bytes = None
  if need_python:
    with st.spinner("🐍 Đang tính toán Python..."):
      df_info = (
          f"Bảng dữ liệu `dfs`: {list(dataframes_dict.keys())}"
          if dataframes_dict
          else "Không có bảng."
      )
      coder_prompt = (
          f"Câu hỏi: '{user_input}' | {df_info}. Viết code Python ngắn gọn"
          " (dùng `print()` và `plt`, không `plt.show()`):"
      )
      try:
        c_res = client.models.generate_content(
            model="gemini-3.5-flash-lite", contents=coder_prompt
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
    with st.spinner("🎨 Đang sáng tạo hình ảnh sắc nét (FLUX.1)..."):
      generated_art_bytes, art_engine_used = generate_pro_image(
          image_prompt_en, gemini_api_key=gemini_key
      )
      if not generated_art_bytes:
        st.warning(
            f"⚠️ Không thể xuất ảnh trực tiếp ({art_engine_used}). Hãy kiểm"
            " tra lại mã `HF_API_KEY` trong Secrets!"
        )

  # BƯỚC 3: TỔNG HỢP NGỮ CẢNH
  full_instruction = (
      f"{system_prompt}\nThời gian hiện tại: {get_vietnam_time_str()}.\n"
  )
  if st.session_state.long_term_memory.strip():
    full_instruction += (
        f"Ghi nhớ về người dùng:\n{st.session_state.long_term_memory.strip()}\n"
    )
  if doc_context:
    full_instruction += f"Tài liệu:\n{doc_context[:80000]}\n"
  if st.session_state.website_context:
    full_instruction += f"Website:\n{st.session_state.website_context}\n"
  if auto_sources_text:
    full_instruction += (
        "\n--- DỮ LIỆU THỜI GIAN THỰC TỪ INTERNET (ƯU TIÊN SỐ 1) ---\n"
        "Trả lời chính xác theo dữ liệu mới nhất dưới đây và gắn link URL cụ thể:\n"
        + auto_sources_text
        + "\n"
    )
  if python_exec_result:
    full_instruction += f"Số liệu Python:\n{python_exec_result}\n"
  if generated_art_bytes:
    full_instruction += (
        f"\n[HỆ THỐNG ĐÃ VẼ XONG HÌNH ẢNH BẰNG {art_engine_used} THEO MÔ TẢ:"
        f" '{image_prompt_en}'. Hãy giới thiệu ngắn gọn tác phẩm này.]\n"
    )
  # BƯỚC 4: XUẤT CÂU TRẢ LỜI & HÌNH ẢNH
  with st.chat_message("assistant"):
    response_placeholder = st.empty()
    full_response = ""
    success = False

    # Nhánh 1: Groq Llama-3.3-70B (Siêu tốc)
    if (
        model_choice.startswith("groq-")
        and groq_key
        and not uploaded_images
        and len(full_instruction) < 18000
    ):
      try:
        g_client = Groq(api_key=groq_key)
        g_messages = [{"role": "system", "content": full_instruction}]
        for m in st.session_state.messages[-8:]:
          g_messages.append({"role": m["role"], "content": m["content"]})

        g_stream = g_client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=g_messages,
            temperature=0.35,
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

        art_cap = f"🎨 Tác phẩm vẽ bởi {art_engine_used}" if art_engine_used else "🎨 Hình ảnh AI"
        if generated_chart_bytes:
          st.image(generated_chart_bytes, caption="Biểu đồ do AI vẽ")
        if generated_art_bytes:
          st.image(generated_art_bytes, caption=art_cap)

        msg_idx = len(st.session_state.messages)
        st.session_state.messages.append({
            "role": "assistant",
            "content": final_text,
            "chart_bytes": generated_chart_bytes,
            "art_bytes": generated_art_bytes,
            "art_caption": art_cap,
        })

        btn_cols = st.columns([1.6, 1.6, 1.8, 3.0])
        with btn_cols[0]:
          st.download_button(
              "📥 Tải Word",
              data=create_word_file(final_text),
              file_name=f"tro_ly_ai_{msg_idx}.docx",
              mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
              key=f"dl_w_{msg_idx}",
          )
        with btn_cols[1]:
          st.download_button(
              "📄 Tải Text",
              data=final_text.encode("utf-8"),
              file_name=f"tro_ly_ai_{msg_idx}.txt",
              mime="text/plain",
              key=f"dl_t_{msg_idx}",
          )
        if generated_art_bytes:
          with btn_cols[2]:
            st.download_button(
                "🖼️ Tải Ảnh",
                data=generated_art_bytes,
                file_name=f"ai_art_{msg_idx}.png",
                mime="image/png",
                key=f"dl_art_{msg_idx}",
            )
        success = True
      except Exception:
        pass

    # Nhánh 2: Google Gemini (Dự phòng & Đa phương tiện)
    if not success:
      chat_history = []
      for i, message in enumerate(st.session_state.messages):
        role = "user" if message["role"] == "user" else "model"
        parts = [types.Part.from_text(text=message["content"])]
        if (
            i == len(st.session_state.messages) - 1
            and role == "user"
            and uploaded_images
        ):
          for _, img_obj in uploaded_images:
            img_byte_arr = BytesIO()
            img_obj.save(img_byte_arr, format="PNG")
            parts.append(
                types.Part.from_bytes(
                    data=img_byte_arr.getvalue(), mime_type="image/png"
                )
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
                  system_instruction=full_instruction, temperature=0.35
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

          art_cap = f"🎨 Tác phẩm vẽ bởi {art_engine_used}" if art_engine_used else "🎨 Hình ảnh AI"
          if generated_chart_bytes:
            st.image(generated_chart_bytes, caption="Biểu đồ do AI vẽ")
          if generated_art_bytes:
            st.image(generated_art_bytes, caption=art_cap)

          msg_idx = len(st.session_state.messages)
          st.session_state.messages.append({
              "role": "assistant",
              "content": final_text,
              "chart_bytes": generated_chart_bytes,
              "art_bytes": generated_art_bytes,
              "art_caption": art_cap,
          })

          btn_cols = st.columns([1.6, 1.6, 1.8, 3.0])
          with btn_cols[0]:
            st.download_button(
                "📥 Tải Word",
                data=create_word_file(final_text),
                file_name=f"tro_ly_ai_{msg_idx}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"dl_w_{msg_idx}",
            )
          with btn_cols[1]:
            st.download_button(
                "📄 Tải Text",
                data=final_text.encode("utf-8"),
                file_name=f"tro_ly_ai_{msg_idx}.txt",
                mime="text/plain",
                key=f"dl_t_{msg_idx}",
            )
          if generated_art_bytes:
            with btn_cols[2]:
              st.download_button(
                  "🖼️ Tải Ảnh",
                  data=generated_art_bytes,
                  file_name=f"ai_art_{msg_idx}.png",
                  mime="image/png",
                  key=f"dl_art_{msg_idx}",
              )
          success = True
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
      st.error("⚠️ Các máy chủ AI đang bận tạm thời, vui lòng thử lại sau ít giây!")
