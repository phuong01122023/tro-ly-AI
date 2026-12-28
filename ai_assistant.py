import contextlib
from datetime import datetime, timedelta, timezone
from io import BytesIO, StringIO
import ipaddress
import json
import re
import socket
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup
from ddgs import DDGS
from docx import Document
from google import genai
from google.genai import types
from groq import Groq
import matplotlib.pyplot as plt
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

# -------------------- 2. HÀM ĐỌC WEBSITE AN TOÀN --------------------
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
    raise ValueError("Bạn chưa nhập đường link website.")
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
      "User-Agent": "Mozilla/5.0 (compatible; PersonalAIAssistant/4.0)",
      "Accept": "text/html,application/xhtml+xml,text/plain",
  }
  with requests.Session() as session:
    for _ in range(6):
      current_url = validate_public_url(current_url)
      response = session.get(
          current_url, headers=headers, timeout=(10, 20), allow_redirects=False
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
        raise ValueError("Không hỗ trợ định dạng trang này.")
      lines = [
          line.strip() for line in page_text.splitlines() if line.strip()
      ]
      page_text = "\n".join(lines)
      if not page_text:
        raise ValueError("Trang web trống.")
      return title or current_url, page_text[:40000]
  raise ValueError("Chuyển hướng quá nhiều lần.")

# -------------------- 3. TÌM KIẾM CHUYÊN SÂU (TAVILY + DUCKDUCKGO) --------------------
def smart_search_internet(
    query: str, tavily_key: str = "", max_results: int = 5
) -> tuple[list[dict], str]:
  """Ưu tiên dùng Tavily AI Search (sạch, chuẩn), tự động lùi về DuckDuckGo nếu chưa có key."""
  if not query.strip():
    return [], "Không có từ khóa"

  # Phương án 1: Dùng Tavily AI Search (Đẳng cấp Perplexity)
  if tavily_key.strip():
    try:
      tavily = TavilyClient(api_key=tavily_key.strip())
      res = tavily.search(
          query=query.strip(),
          search_depth="advanced",
          max_results=max_results,
          include_raw_content=False,
      )
      sources = []
      for item in res.get("results", []):
        sources.append({
            "title": item.get("title", "Nguồn tin").strip(),
            "url": item.get("url", "").strip(),
            "snippet": item.get("content", "").strip(),
            "content": item.get("content", "")[:12000],
        })
      if sources:
        return sources, "Tavily AI Search (Chuyên sâu)"
    except Exception:
      pass  # Nếu lỗi thì tự động nhảy xuống DuckDuckGo bên dưới

  # Phương án 2: Dự phòng bằng DuckDuckGo
  results = DDGS().text(query.strip(), region="vn-vi", max_results=max_results)
  sources, seen_urls = [], set()
  for item in results or []:
    url = item.get("href") or item.get("url")
    if not url:
      continue
    try:
      url = validate_public_url(url)
    except Exception:
      continue
    normalized = url.split("#", 1)[0]
    if normalized in seen_urls:
      continue
    seen_urls.add(normalized)
    snippet = (item.get("body") or item.get("snippet") or "").strip()
    try:
      title, content = fetch_website_text(normalized)
      sources.append({
          "title": title or item.get("title", "Nguồn web"),
          "url": normalized,
          "snippet": snippet,
          "content": content[:10000],
      })
    except Exception:
      if snippet:
        sources.append({
            "title": (item.get("title") or "Nguồn web").strip(),
            "url": normalized,
            "snippet": snippet,
            "content": snippet,
        })
    if len(sources) >= max_results:
      break
  return sources, "DuckDuckGo Search"

def format_sources_for_ai(sources: list[dict]) -> str:
  blocks = []
  for idx, s in enumerate(sources, start=1):
    blocks.append(
        f"[NGUỒN {idx}]\nTiêu đề: {s['title']}\nURL: {s['url']}\n"
        f"Nội dung chi tiết: {s['content']}"
    )
  return "\n\n".join(blocks)
def create_word_file(content: str) -> bytes:
  doc = Document()
  doc.add_heading("Báo Cáo Từ Siêu Trợ Lý AI V4.0", level=1)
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
    result_text = output_buffer.getvalue().strip()
    return (
        result_text or "(Code chạy thành công, không có dữ liệu in ra)",
        chart_buffer,
    )
  except Exception as exc:
    return f"Lỗi thực thi Python: {exc}", None

# -------------------- 4. CẤU HÌNH GIAO DIỆN --------------------
st.set_page_config(page_title="Siêu Trợ Lý AI V4.0", page_icon="👑", layout="wide")
st.title(
    "👑 Siêu Trợ Lý AI V4.0 (Hội Đồng Đa AI • Tavily Search • Chạy Python)"
)
st.caption(f"🕒 Thời gian hệ thống: **{get_vietnam_time_str()}**")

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
  st.header("⚙️ Trung Tâm Điều Khiển Đa AI")

  # 1. Quản lý Gemini API Key
  if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"].strip():
    gemini_key = st.secrets["GEMINI_API_KEY"].strip()
    st.success("🔒 Gemini API: Đã khóa an toàn")
    if st.checkbox("Đổi Gemini Key tạm thời"):
      custom_g = st.text_input("Nhập Gemini Key:", type="password")
      if custom_g.strip():
        gemini_key = custom_g.strip()
  else:
    gemini_key = st.text_input("Nhập Gemini API Key:", type="password")
    if not gemini_key:
      st.warning("⚠️ Vui lòng nhập Gemini API Key!")
      st.stop()

  # 2. Quản lý Tavily Search Key & Groq Key (Tự động lấy từ Secrets)
  tavily_key = st.secrets.get("TAVILY_API_KEY", "").strip()
  groq_key = st.secrets.get("GROQ_API_KEY", "").strip()

  with st.expander("🔑 Trạng thái API Mở Rộng (Tavily & Groq)"):
    if tavily_key:
      st.success("✅ Tavily Search API: Đã kết nối")
    else:
      tavily_key = st.text_input(
          "Nhập Tavily Key (tùy chọn):", type="password"
      )
    if groq_key:
      st.success("✅ Groq Llama-3.3 API: Đã kết nối")
    else:
      groq_key = st.text_input("Nhập Groq Key (tùy chọn):", type="password")

  model_choice = st.selectbox(
      "Mô hình Gemini ưu tiên:",
      [
          "gemini-3.5-flash-lite",
          "gemini-3.5-flash",
          "gemini-3.6-flash",
          "gemini-3.8-flash",
      ],
      index=0,
  )

  st.divider()
  st.subheader("🧠 Nâng Cấp Trí Tuệ AI")
  multi_ai_council = st.toggle(
      "👑 Bật Hội Đồng Chuyên Gia Đa AI (Gemini + Llama 3.3)",
      value=bool(groq_key),
      help=(
          "Cho cả Gemini và Llama 3.3 70B (Groq) cùng phân tích độc lập, sau"
          " đó tổng hợp ra câu trả lời thông minh nhất."
      ),
  )
  python_interpreter_mode = st.toggle(
      "🐍 Bật Tự Chạy Code Python & Vẽ Biểu Đồ",
      value=True,
  )
  auto_search_enabled = st.toggle(
      "🌐 Bật Tự Động Tìm Kiếm Internet",
      value=True,
  )

  st.divider()
  st.subheader("🧬 Trí Nhớ Vĩnh Viễn (Xuất / Nhập)")
  st.session_state.long_term_memory = st.text_area(
      "Hồ sơ & Ghi nhớ cố định:",
      value=st.session_state.long_term_memory,
      placeholder="Nhập thông tin cá nhân, sở thích, nguyên tắc làm việc...",
      height=80,
  )
  col_mem1, col_mem2 = st.columns(2)
  with col_mem1:
    st.download_button(
        label="💾 Lưu Trí Nhớ",
        data=json.dumps(
            {"memory": st.session_state.long_term_memory}, ensure_ascii=False
        ).encode("utf-8"),
        file_name="tri_nho_ai.json",
        mime="application/json",
        use_container_width=True,
    )
  with col_mem2:
    mem_file = st.file_uploader(
        "Nạp Trí Nhớ", type=["json"], label_visibility="collapsed"
    )
    if mem_file is not None:
      try:
        loaded_data = json.loads(mem_file.getvalue().decode("utf-8"))
        if "memory" in loaded_data:
          st.session_state.long_term_memory = loaded_data["memory"]
          st.success("Đã khôi phục trí nhớ!")
      except Exception:
        st.error("File không hợp lệ.")

  with st.expander("🛠️ Luật chơi Giao tiếp (System Prompt)"):
    system_prompt = st.text_area(
        "Vai trò của AI:",
        value=(
            "Bạn là Siêu Trợ Lý AI cá nhân xuất sắc, tư duy chiến lược sắc bén"
            " và giao tiếp chủ động như một cộng sự thực thụ.\n"
            "QUY TẮC BẮT BUỘC:\n"
            "1. Trả lời rõ ràng, có cấu trúc gạch đầu dòng, phân tích đa chiều"
            " và gắn đường link URL cụ thể lấy từ dữ liệu Internet được cung"
            " cấp (tuyệt đối không tự bịa tên báo).\n"
            "2. Luôn kết thúc câu trả lời bằng mục '💡 Gợi ý & Câu hỏi mở"
            " rộng:' để hỏi lại người dùng làm rõ nhu cầu và đề xuất 2–3 bước"
            " hành động tiếp theo thiết thực."
        ),
        height=160,
    )
# Vẫn nằm trong khối `with st.sidebar:` (thụt lề 2 dấu cách)
  st.divider()
  st.subheader("📁 Nạp Tài Liệu, Bảng Tính & Ảnh")
  uploaded_files = st.file_uploader(
      "Hỗ trợ Ảnh, Word, Excel, CSV, PDF, Code:",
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
          img = Image.open(file)
          uploaded_images.append((file.name, img))
        elif fname.endswith(".pdf"):
          reader = PdfReader(file)
          text = "\n".join(page.extract_text() or "" for page in reader.pages)
          doc_context += f"\n--- FILE PDF: {file.name} ---\n{text}\n"
        elif fname.endswith(".docx"):
          doc = Document(file)
          text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
          doc_context += f"\n--- FILE WORD: {file.name} ---\n{text}\n"
        elif fname.endswith(".xlsx"):
          excel_file = pd.ExcelFile(file)
          for sheet in excel_file.sheet_names:
            df = pd.read_excel(excel_file, sheet_name=sheet)
            key_name = f"{file.name}_{sheet}"
            dataframes_dict[key_name] = df
            doc_context += (
                f"\n--- BẢNG EXCEL [{key_name}] (Cột: {list(df.columns)}, Số"
                f" dòng: {len(df)}) ---\n{df.head(30).to_string()}\n"
            )
        elif fname.endswith(".csv"):
          df = pd.read_csv(file)
          dataframes_dict[file.name] = df
          doc_context += (
              f"\n--- BẢNG CSV [{file.name}] (Cột: {list(df.columns)}, Số dòng:"
              f" {len(df)}) ---\n{df.head(30).to_string()}\n"
          )
        else:
          text = file.getvalue().decode("utf-8", errors="ignore")
          doc_context += f"\n--- FILE: {file.name} ---\n{text}\n"
      except Exception as exc:
        st.error(f"Lỗi đọc file {file.name}: {exc}")

    if doc_context:
      st.success(f"📄 Đã nạp dữ liệu ({len(doc_context):,} ký tự)")
    if dataframes_dict:
      st.info(f"📊 Đã nạp {len(dataframes_dict)} bảng dữ liệu.")
    if uploaded_images:
      st.success(f"🖼️ Đã nạp {len(uploaded_images)} hình ảnh")
      for img_name, img_obj in uploaded_images:
        st.image(img_obj, caption=img_name, use_container_width=True)

  st.divider()
  st.subheader("🌐 Đọc nhanh 1 Link Website")
  website_url_input = st.text_input("Dán link:", placeholder="https://...")
  col1, col2 = st.columns(2)
  with col1:
    if st.button("📖 Đọc link", use_container_width=True):
      try:
        with st.spinner("Đang đọc..."):
          title, w_text = fetch_website_text(website_url_input)
        st.session_state.website_context = w_text
        st.session_state.website_title = title
        st.session_state.website_url = website_url_input.strip()
        st.success(f"Đã đọc: {title}")
      except Exception as exc:
        st.error(f"Lỗi: {exc}")
  with col2:
    if st.button("Xóa link", use_container_width=True):
      st.session_state.website_context = ""
      st.session_state.website_title = ""
      st.session_state.website_url = ""

  if st.button("🗑️ Xóa lịch sử trò chuyện", use_container_width=True):
    st.session_state.messages = []
    st.rerun()

# -------------------- 6. HIỂN THỊ LỊCH SỬ & BIỂU ĐỒ --------------------
for idx, msg in enumerate(st.session_state.messages):
  with st.chat_message(msg["role"]):
    st.markdown(msg["content"])
    if msg.get("chart_bytes"):
      st.image(msg["chart_bytes"], caption="Biểu đồ do AI tự lập trình vẽ")
    if msg["role"] == "assistant" and msg["content"]:
      col_dl1, col_dl2, _ = st.columns([1.6, 1.6, 4.8])
      with col_dl1:
        st.download_button(
            label="📥 Tải file Word (.docx)",
            data=create_word_file(msg["content"]),
            file_name=f"sieu_tro_ly_ai_{idx}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_docx_{idx}",
        )
      with col_dl2:
        st.download_button(
            label="📄 Tải file Text (.txt)",
            data=msg["content"].encode("utf-8"),
            file_name=f"sieu_tro_ly_ai_{idx}.txt",
            mime="text/plain",
            key=f"dl_txt_{idx}",
        )
# -------------------- 7. XỬ LÝ CHAT HỘI ĐỒNG ĐA AI --------------------
if user_input := st.chat_input(
    "Hỏi bất cứ điều gì — Hội đồng Đa AI sẽ tra cứu, phân tích và phản biện..."
):
  st.session_state.messages.append({"role": "user", "content": user_input})
  with st.chat_message("user"):
    st.markdown(user_input)

  client = genai.Client(api_key=gemini_key)
  backup_models = [
      model_choice,
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
      "gemini-3.6-flash",
      "gemini-3.8-flash",
  ]
  models_to_try = list(dict.fromkeys(backup_models))

  # TẦNG 1: TÌM KIẾM CHUYÊN SÂU (TAVILY AI + DUCKDUCKGO)
  auto_sources_text = ""
  found_links_summary = ""
  if auto_search_enabled:
    with st.status(
        "🌐 Tầng 1: Đang tra cứu thông tin thời gian thực...", expanded=True
    ) as status:
      search_keyword = user_input.strip()
      for m_name in models_to_try:
        try:
          kw_prompt = (
              f"Thời gian hiện tại: {get_vietnam_time_str()}.\n"
              f"Câu hỏi: '{user_input}'\n"
              "Viết lại thành 1 cụm từ khóa tìm kiếm tiếng Việt chuẩn chính tả"
              " (tối đa 8 từ), chỉ trả về đúng từ khóa:"
          )
          kw_res = client.models.generate_content(
              model=m_name, contents=kw_prompt
          )
          if kw_res.text and len(kw_res.text.strip()) > 2:
            search_keyword = kw_res.text.strip().replace('"', "")
            break
        except Exception:
          continue

      status.update(label=f"🔎 Đang tìm kiếm: '{search_keyword}'...")
      try:
        found_sources, engine_used = smart_search_internet(
            search_keyword, tavily_key=tavily_key, max_results=5
        )
        if found_sources:
          auto_sources_text = format_sources_for_ai(found_sources)
          links_list = "\n".join(
              [f"- [{s['title']}]({s['url']})" for s in found_sources]
          )
          found_links_summary = (
              f"\n\n---\n**🌐 Nguồn Internet ({engine_used} — từ khóa:"
              f" '{search_keyword}'):**\n"
              + links_list
          )
          status.update(
              label=(
                  f"✅ Đã đọc xong {len(found_sources)} nguồn từ {engine_used}!"
              ),
              state="complete",
          )
        else:
          status.update(
              label="⚠️ Không tìm thấy bài viết mới phù hợp.", state="complete"
          )
      except Exception as e:
        status.update(label=f"⚠️ Lỗi tìm kiếm: {e}", state="complete")

  # TẦNG 2: CHẠY CODE PYTHON TÍNH TOÁN & VẼ BIỂU ĐỒ
  python_exec_result = ""
  generated_chart_bytes = None
  if python_interpreter_mode:
    with st.status(
        "🐍 Tầng 2: Kiểm tra tính toán số học & vẽ biểu đồ...", expanded=False
    ) as py_status:
      df_info = (
          f"Các bảng dữ liệu trong `dfs`: {list(dataframes_dict.keys())}"
          if dataframes_dict
          else "Không có bảng dữ liệu."
      )
      coder_prompt = (
          f"Câu hỏi: '{user_input}' | Bảng dữ liệu: {df_info}\n"
          "Nếu cần tính toán phức tạp, thống kê Excel/CSV hoặc vẽ biểu đồ, viết"
          " code Python hoàn chỉnh (chỉ dùng `print()` và `plt`, không dùng"
          " `plt.show()`). Nếu không cần, trả về đúng chữ: NO_CODE"
      )
      raw_code = ""
      for m_name in models_to_try:
        try:
          code_res = client.models.generate_content(
              model=m_name, contents=coder_prompt
          )
          raw_code = (code_res.text or "").strip()
          if raw_code:
            break
        except Exception:
          continue

      if raw_code and "NO_CODE" not in raw_code.upper():
        match = re.search(r"```(?:python)?\n(.*?)```", raw_code, re.DOTALL)
        clean_code = match.group(1).strip() if match else raw_code
        out_text, chart_buf = execute_ai_python_code(clean_code, dataframes_dict)
        python_exec_result = (
            f"Code Python:\n```python\n{clean_code}\n```\nKết quả:\n{out_text}"
        )
        if chart_buf:
          generated_chart_bytes = chart_buf.getvalue()
        py_status.update(
            label="✅ Đã tính toán xong bằng Python!", state="complete"
        )
      else:
        py_status.update(label="💡 Không cần chạy code.", state="complete")

  # TỔNG HỢP DỮ LIỆU
  full_instruction = (
      f"{system_prompt}\n\n"
      f"--- THỜI GIAN THỰC ---\nHiện tại là: {get_vietnam_time_str()}.\n"
  )
  if st.session_state.long_term_memory.strip():
    full_instruction += (
        "\n--- TRÍ NHỚ VĨNH VIỄN ---\n"
        + st.session_state.long_term_memory.strip()
        + "\n"
    )
  if doc_context:
    full_instruction += (
        "\n--- TÀI LIỆU ĐÍNH KÈM ---\n" + doc_context[:100000] + "\n"
    )
  if st.session_state.website_context:
    full_instruction += (
        f"\n--- WEBSITE ĐANG ĐỌC ({st.session_state.website_url}) ---\n"
        + st.session_state.website_context
        + "\n"
    )
  if auto_sources_text:
    full_instruction += (
        "\n--- DỮ LIỆU TÌM KIẾM INTERNET ---\n"
        "Tổng hợp chi tiết thông tin mới nhất từ các nguồn dưới đây và gắn"
        " link URL cụ thể vào từng mục:\n"
        + auto_sources_text
    )
  if python_exec_result:
    full_instruction += (
        "\n--- KẾT QUẢ TÍNH TOÁN PYTHON ---\n" + python_exec_result
    )

  # TẦNG 3: HỘI ĐỒNG CHUYÊN GIA ĐA AI (LLAMA 3.3 PHẢN BIỆN + GEMINI TỔNG HỢP)
  llama_opinion = ""
  # TẦNG 3: HỘI ĐỒNG CHUYÊN GIA ĐA AI (GROQ TỰ XOAY VÒNG MODEL + GIỚI HẠN TOKEN AN TOÀN)
  llama_opinion = ""
  if multi_ai_council and groq_key:
    with st.status(
        "👑 Tầng 3: Hội đồng Đa AI đang họp bàn (Chuyên gia Groq phân tích"
        " chéo)...",
        expanded=False,
    ) as council_status:
      groq_client = Groq(api_key=groq_key)
      # Danh sách các model Groq miễn phí tự động dự phòng cho nhau
      groq_models = [
          "llama-3.3-70b-versatile",
          "llama-3.1-8b-instant",
          "meta-llama/llama-4-scout-17b-16e-instruct",
          "qwen/qwen3-32b",
          "gemma2-9b-it",
      ]

      # Rút gọn ngữ cảnh dưới 7.500 ký tự để không bao giờ vượt giới hạn gói miễn phí của Groq
      safe_groq_context = full_instruction[:7500]
      groq_success = False
      last_groq_err = ""

      for g_model in groq_models:
        try:
          groq_res = groq_client.chat.completions.create(
              model=g_model,
              messages=[
                  {"role": "system", "content": safe_groq_context},
                  {"role": "user", "content": user_input},
              ],
              temperature=0.4,
              max_tokens=1200,
          )
          llama_opinion = groq_res.choices[0].message.content or ""
          if llama_opinion:
            full_instruction += (
                "\n\n--- GÓC NHÌN PHẢN BIỆN TỪ CHUYÊN GIA HỘI ĐỒNG"
                f" ({g_model}) ---\n"
                "Hãy đối chiếu góc nhìn dưới đây với dữ liệu của bạn, chắt lọc"
                " những ý sắc bén nhất và loại bỏ sai sót để viết ra câu trả"
                " lời hoàn hảo nhất cho người dùng:\n"
                + llama_opinion
            )
            council_status.update(
                label=f"✅ Chuyên gia Groq ({g_model}) đã hoàn tất phân tích chéo!",
                state="complete",
            )
            groq_success = True
            break
        except Exception as exc:
          last_groq_err = str(exc)
          continue

      if not groq_success:
        council_status.update(
            label=f"⚠️ Hội đồng Groq tạm vắng ({last_groq_err[:120]}), Gemini tự chủ trì.",
            state="complete",
        )
      except Exception as e:
        council_status.update(
            label=f"⚠️ Chuyên gia Llama 3.3 tạm vắng ({e}), Gemini tự chủ trì.",
            state="complete",
        )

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

  # XUẤT KẾT QUẢ CUỐI CÙNG (XOAY VÒNG MODEL CHỐNG LỖI 503/429)
  with st.chat_message("assistant"):
    response_placeholder = st.empty()
    full_response = ""
    success = False
    last_error = ""

    for current_model in models_to_try:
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

        if generated_chart_bytes:
          st.image(
              generated_chart_bytes, caption="Biểu đồ do AI tự lập trình vẽ"
          )

        if current_model != model_choice:
          st.caption(f"⚡ Đã tự động dùng model dự phòng: **{current_model}**")

        st.session_state.messages.append({
            "role": "assistant",
            "content": final_text,
            "chart_bytes": generated_chart_bytes,
        })
        success = True
        st.rerun()

      except Exception as exc:
        last_error = str(exc)
        if any(
            err in last_error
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
        else:
          st.error(f"Lỗi hệ thống: {exc}")
          break

    if not success:
      st.error(
          "⚠️ Các máy chủ AI miễn phí hiện đang quá tải tạm thời. Bạn hãy thử"
          " lại sau 1–2 phút nhé!"
      )