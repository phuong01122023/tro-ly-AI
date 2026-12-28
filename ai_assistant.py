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
import matplotlib.pyplot as plt
import openpyxl
import pandas as pd
from PIL import Image
from pypdf import PdfReader
import requests
import streamlit as st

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
    raise ValueError("Chỉ hỗ trợ đường link bắt đầu bằng http:// hoặc https://.")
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
      "User-Agent": "Mozilla/5.0 (compatible; PersonalAIAssistant/3.5)",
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

# -------------------- 3. TÌM KIẾM MẠNG, XUẤT WORD & CHẠY PYTHON --------------------
def search_web(query: str, max_results: int = 5) -> list[dict]:
  if not query.strip():
    return []
  results = DDGS().text(query.strip(), region="vn-vi", max_results=max_results)
  cleaned, seen_urls = [], set()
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
    cleaned.append({
        "title": (item.get("title") or "Không có tiêu đề").strip(),
        "url": normalized,
        "snippet": (item.get("body") or item.get("snippet") or "").strip(),
    })
    if len(cleaned) >= max_results:
      break
  return cleaned

def collect_search_sources(
    query: str, max_results: int = 5
) -> tuple[list[dict], list[str]]:
  results = search_web(query, max_results=max_results)
  sources, errors = [], []
  for res in results:
    try:
      title, content = fetch_website_text(res["url"])
      sources.append({
          "title": title or res["title"],
          "url": res["url"],
          "snippet": res["snippet"],
          "content": content[:12000],
      })
    except Exception as exc:
      if res["snippet"]:
        sources.append({
            "title": res["title"],
            "url": res["url"],
            "snippet": res["snippet"],
            "content": res["snippet"],
        })
      else:
        errors.append(f"{res['url']}: {exc}")
  return sources, errors

def format_sources_for_ai(sources: list[dict]) -> str:
  blocks = []
  for idx, s in enumerate(sources, start=1):
    blocks.append(
        f"[NGUỒN {idx}]\nTiêu đề: {s['title']}\nURL: {s['url']}\n"
        f"Nội dung: {s['content']}"
    )
  return "\n\n".join(blocks)

def create_word_file(content: str) -> bytes:
  doc = Document()
  doc.add_heading("Báo Cáo Từ Siêu Trợ Lý AI", level=1)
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
  """Chạy an toàn đoạn code Python do AI viết để tính toán và vẽ biểu đồ."""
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
st.set_page_config(page_title="Siêu Trợ Lý AI V3.5", page_icon="🚀", layout="wide")
st.title(
    "🚀 Siêu Trợ Lý AI (Tự Tìm Mạng • Tư Duy Phản Biện • Tự Chạy Python)"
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
# -------------------- 5. SIDEBAR (NỬA TRÊN) --------------------
with st.sidebar:
  st.header("⚙️ Trung Tâm Điều Khiển")

  # Khóa API tự động
  if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"].strip():
    api_key = st.secrets["GEMINI_API_KEY"].strip()
    st.success("🔒 API Key đã tự động nạp và khóa an toàn.")
    if st.checkbox("Mở khóa dùng API Key khác"):
      custom_key = st.text_input("Nhập Gemini API Key:", type="password")
      if custom_key.strip():
        api_key = custom_key.strip()
  else:
    api_key = st.text_input("Nhập Gemini API Key:", type="password")
    if not api_key:
      st.warning("⚠️ Vui lòng nhập API Key để mở khóa!")
      st.stop()

  model_choice = st.selectbox(
      "Mô hình ưu tiên (Tự đổi nếu hết lượt):",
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
  deep_thinking_mode = st.toggle(
      "🔥 Bật Tư Duy Phản Biện 2 Vòng",
      value=False,
      help=(
          "AI sẽ tự lập dàn ý, tự phản biện tìm lỗi sai của chính mình rồi mới"
          " chốt câu trả lời hoàn hảo nhất."
      ),
  )
  python_interpreter_mode = st.toggle(
      "🐍 Bật Tự Chạy Code Python & Vẽ Biểu Đồ",
      value=True,
      help=(
          "AI tự viết và chạy code Python khi gặp bài toán tính toán phức tạp,"
          " thống kê Excel hoặc yêu cầu vẽ biểu đồ."
      ),
  )
  auto_search_enabled = st.toggle(
      "🌐 Bật Tự Động Tìm Kiếm Internet",
      value=True,
      help="AI tự động tra cứu mạng khi cần dữ kiện thực tế mới.",
  )

  st.divider()
  st.subheader("🧬 Trí Nhớ Vĩnh Viễn (Xuất / Nhập)")
  st.session_state.long_term_memory = st.text_area(
      "Hồ sơ & Ghi nhớ cố định:",
      value=st.session_state.long_term_memory,
      placeholder="Nhập thông tin cá nhân, sở thích, nguyên tắc làm việc...",
      height=90,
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
        st.error("File trí nhớ không hợp lệ.")

 with st.expander("🛠️ Chỉnh sửa Luật chơi (System Prompt)"):
    system_prompt = st.text_area(
        "Vai trò của AI:",
        value=(
            "Bạn là Siêu Trợ Lý AI cá nhân xuất sắc, tư duy chiến lược sắc bén"
            " và giao tiếp chủ động như một cộng sự thực thụ.\n"
            "QUY TẮC GIAO TIẾP BẮT BUỘC:\n"
            "1. Trả lời rõ ràng, có cấu trúc gạch đầu dòng, phân tích đa chiều"
            " và dẫn chứng nguồn URL cụ thể (nếu có dữ liệu Internet).\n"
            "2. KHÔNG BAO GIỜ kết thúc câu trả lời một cách thụ động. Ở cuối"
            " mỗi phản hồi, hãy luôn có một mục nhỏ '💡 Gợi ý & Câu hỏi mở"
            " rộng:' để:\n"
            "   - Hỏi lại người dùng nếu câu hỏi còn thiếu dữ kiện hoặc có nhiều"
            " hướng giải quyết khác nhau (nêu rõ lợi ích nếu người dùng cung"
            " cấp thêm thông tin).\n"
            "   - Chủ động đề xuất 2–3 bước hành động tiếp theo thiết thực nhất"
            " mà bạn có thể làm giúp họ ngay lập tức (như phân tích sâu hơn,"
            " lập bảng so sánh, xuất báo cáo Word, vẽ biểu đồ...)."
        ),
        height=180,
    )
# -------------------- SIDEBAR (NỬA DƯỚI - GIỮ THỤT LỀ TRONG WITH ST.SIDEBAR) --------------------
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
      st.info(
          f"📊 Đã nạp {len(dataframes_dict)} bảng dữ liệu sẵn sàng cho Python"
          " phân tích."
      )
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
# -------------------- 7. XỬ LÝ CHAT SIÊU TRÍ TUỆ --------------------
if user_input := st.chat_input(
    "Giao nhiệm vụ phức tạp, tính toán số liệu hoặc hỏi tin tức..."
):
  st.session_state.messages.append({"role": "user", "content": user_input})
  with st.chat_message("user"):
    st.markdown(user_input)

  client = genai.Client(api_key=api_key)
  backup_models = [
      model_choice,
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
      "gemini-3.6-flash",
      "gemini-3.8-flash",
  ]
  models_to_try = list(dict.fromkeys(backup_models))

  # TẦNG 1: LUÔN TỰ ĐỘNG TÌM KIẾM MẠNG KHI BẬT CÔNG TẮC
  auto_sources_text = ""
  found_links_summary = ""
  if auto_search_enabled:
    with st.status(
        "🌐 Tầng 1: Đang tự động tìm kiếm thông tin mới trên Internet...",
        expanded=True,
    ) as status:
      # Dùng AI tối ưu từ khóa tìm kiếm (nếu lỗi thì dùng thẳng câu hỏi gốc của bạn)
      search_keyword = user_input.strip()
      for m_name in models_to_try:
        try:
          kw_prompt = (
              f"Thời gian hiện tại: {get_vietnam_time_str()}.\n"
              f"Câu hỏi: '{user_input}'\n"
              "Hãy viết lại thành 1 cụm từ khóa tìm kiếm Google tiếng Việt ngắn"
              " gọn, chuẩn chính tả (tối đa 8 từ), chỉ trả về đúng từ khóa:"
          )
          kw_res = client.models.generate_content(
              model=m_name, contents=kw_prompt
          )
          if kw_res.text and len(kw_res.text.strip()) > 2:
            search_keyword = kw_res.text.strip().replace('"', "")
            break
        except Exception:
          continue

      status.update(label=f"🔎 Đang tra cứu mạng: '{search_keyword}'...")
      try:
        found_sources, search_errs = collect_search_sources(
            search_keyword, max_results=5
        )
        if found_sources:
          auto_sources_text = format_sources_for_ai(found_sources)
          links_list = "\n".join(
              [f"- [{s['title']}]({s['url']})" for s in found_sources]
          )
          found_links_summary = (
              "\n\n---\n**🌐 Nguồn Internet AI đã tự tra cứu"
              f" ({search_keyword}):**\n"
              + links_list
          )
          status.update(
              label=f"✅ Đã đọc xong {len(found_sources)} nguồn từ Internet!",
              state="complete",
          )
        else:
          status.update(
              label=(
                  f"⚠️ DuckDuckGo không trả về bài viết nào cho '{search_keyword}'."
              ),
              state="complete",
          )
      except Exception as e:
        status.update(
            label=f"⚠️ Lỗi kết nối công cụ tìm kiếm: {e}", state="complete"
        )

  # TẦNG 2: TỰ CHẠY CODE PYTHON ĐỂ TÍNH TOÁN CHÍNH XÁC HOẶC VẼ BIỂU ĐỒ
  python_exec_result = ""
  generated_chart_bytes = None
  if python_interpreter_mode:
    with st.status(
        "🐍 Tầng 2: Kiểm tra nhu cầu tính toán số học / vẽ biểu đồ...",
        expanded=False,
    ) as py_status:
      df_info = (
          "Các bảng dữ liệu pandas có sẵn trong biến dictionary `dfs`:"
          f" {list(dataframes_dict.keys())}"
          if dataframes_dict
          else "Không có bảng dữ liệu nào."
      )
      coder_prompt = (
          f"Câu hỏi người dùng: '{user_input}'\n"
          f"Thông tin bảng dữ liệu: {df_info}\n"
          "Nếu câu hỏi yêu cầu tính toán phức tạp, thống kê số liệu từ bảng"
          " Excel/CSV hoặc vẽ biểu đồ, hãy viết một đoạn code Python hoàn"
          " chỉnh (chỉ dùng `print()` để xuất kết quả và `plt` để vẽ biểu đồ,"
          " không dùng `plt.show()`). Truy cập bảng qua `dfs['ten_bang']`.\n"
          "Nếu câu hỏi KHÔNG cần tính toán hay vẽ biểu đồ, trả về đúng chữ:"
          " NO_CODE"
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
        py_status.update(label="⚙️ Đang chạy code Python tính toán...")
        out_text, chart_buf = execute_ai_python_code(clean_code, dataframes_dict)
        python_exec_result = (
            f"Code AI đã chạy:\n```python\n{clean_code}\n```\n"
            f"Kết quả thực tế từ máy tính:\n{out_text}"
        )
        if chart_buf:
          generated_chart_bytes = chart_buf.getvalue()
        py_status.update(
            label="✅ Đã tính toán xong bằng Python (Chính xác 100%)!",
            state="complete",
        )
      else:
        py_status.update(
            label="💡 Không cần chạy code tính toán.", state="complete"
        )

  # TỔNG HỢP DỮ LIỆU VÀO HỆ THỐNG
  full_instruction = (
      f"{system_prompt}\n\n"
      f"--- THỜI GIAN THỰC ---\nHiện tại là: {get_vietnam_time_str()}.\n"
  )
  if st.session_state.long_term_memory.strip():
    full_instruction += (
        "\n--- TRÍ NHỚ VĨNH VIỄN VỀ NGƯỜI DÙNG ---\n"
        + st.session_state.long_term_memory.strip()
        + "\n"
    )
  if doc_context:
    full_instruction += (
        "\n--- TÀI LIỆU NGƯỜI DÙNG CUNG CẤP ---\n" + doc_context[:100000] + "\n"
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
        "Hãy tổng hợp chi tiết các thông tin mới nhất từ các nguồn dưới đây"
        " để trả lời câu hỏi. Gắn ký hiệu trích dẫn, [2]... vào từng ý.\n"
        + auto_sources_text
    )
  if python_exec_result:
    full_instruction += (
        "\n--- KẾT QUẢ TÍNH TOÁN CHÍNH XÁC TỪ PYTHON ---\n"
        "Hãy sử dụng số liệu thực tế dưới đây để trả lời người dùng:\n"
        + python_exec_result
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

  # TẦNG 3: TƯ DUY PHẢN BIỆN 2 VÒNG (NẾU BẬT) & XUẤT KẾT QUẢ
  with st.chat_message("assistant"):
    response_placeholder = st.empty()
    full_response = ""
    success = False
    last_error = ""

    for current_model in models_to_try:
      try:
        full_response = ""
        if deep_thinking_mode:
          with st.status(
              "🧠 Tầng 3: Đang suy luận nháp và tự phản biện bắt lỗi...",
              expanded=False,
          ) as think_status:
            draft_res = client.models.generate_content(
                model=current_model,
                contents=chat_history,
                config=types.GenerateContentConfig(
                    system_instruction=full_instruction, temperature=0.5
                ),
            )
            draft_text = draft_res.text or ""

            critique_prompt = (
                f"Câu hỏi gốc của người dùng: '{user_input}'\n\n"
                f"Bản trả lời nháp của bạn:\n{draft_text}\n\n"
                "NHIỆM VỤ PHẢN BIỆN: Hãy đóng vai một chuyên gia khó tính,"
                " kiểm tra xem bản nháp trên có sai sót logic, thiếu sót góc"
                " nhìn, hoặc diễn đạt rườm rà không. Sau đó viết lại MỘT BẢN"
                " TRẢ LỜI HOÀN CHỈNH, SẮC BÉN VÀ SÂU SẮC NHẤT cho người dùng"
                " (chỉ xuất bản hoàn chỉnh cuối cùng, không nhắc lại quá trình"
                " nháp)."
            )
            think_status.update(
                label="✨ Đang tổng hợp câu trả lời tối ưu nhất..."
            )
            response_stream = client.models.generate_content_stream(
                model=current_model,
                contents=critique_prompt,
                config=types.GenerateContentConfig(
                    system_instruction=full_instruction, temperature=0.3
                ),
            )
            for chunk in response_stream:
              if chunk.text:
                full_response += chunk.text
                response_placeholder.markdown(full_response + "▌")
            think_status.update(
                label="✅ Đã hoàn tất quy trình Tư duy phản biện 2 vòng!",
                state="complete",
            )
        else:
          response_stream = client.models.generate_content_stream(
              model=current_model,
              contents=chat_history,
              config=types.GenerateContentConfig(
                  system_instruction=full_instruction, temperature=0.4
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
          "⚠️ Các máy chủ AI miễn phí hiện đang quá tải hoặc hết lượt tạm thời."
          " Bạn hãy đợi vài phút rồi thử lại nhé!"
      )