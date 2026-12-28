from datetime import datetime, timedelta, timezone
from io import BytesIO
import ipaddress
import socket
from urllib.parse import urljoin, urlparse

from bs4 import BeautifulSoup
from ddgs import DDGS
from docx import Document
from google import genai
from google.genai import types
import openpyxl
from PIL import Image
from pypdf import PdfReader
import requests
import streamlit as st

# -------------------- 1. THỜI GIAN THỰC (VIỆT NAM) --------------------
def get_vietnam_time_str() -> str:
  """Lấy ngày giờ hiện tại chuẩn múi giờ Việt Nam (UTC+7)."""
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
      "User-Agent": "Mozilla/5.0 (compatible; PersonalAIAssistant/1.0)",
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

# -------------------- 3. CÔNG CỤ TÌM KIẾM & XUẤT FILE --------------------
def search_web(query: str, max_results: int = 5) -> list[dict]:
  if not query.strip():
    return []
  results = DDGS().text(query.strip(), max_results=max_results)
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
    query: str, max_results: int = 4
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
      # Nếu không cào được toàn trang, vẫn giữ lại tóm tắt tìm kiếm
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
  """Tạo file Word (.docx) từ câu trả lời của AI để tải về."""
  doc = Document()
  doc.add_heading("Báo Cáo / Nội Dung Từ Trợ Lý AI", level=1)
  doc.add_paragraph(f"Thời gian xuất: {get_vietnam_time_str()}")
  doc.add_paragraph("-" * 40)
  for line in content.split("\n"):
    if line.strip():
      doc.add_paragraph(line)
  buffer = BytesIO()
  doc.save(buffer)
  buffer.seek(0)
  return buffer.getvalue()
# -------------------- 4. CẤU HÌNH GIAO DIỆN --------------------
st.set_page_config(page_title="Trợ Lý AI Toàn Diện", page_icon="🧠", layout="wide")
st.title("🧠 Trợ Lý AI Toàn Diện (Tự Tìm Mạng • Đọc Ảnh/Word/Excel • Trí Nhớ)")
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
  st.header("⚙️ Cấu hình & Bảo mật")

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
          "gemini-2.5-flash-lite",
          "gemini-2.5-flash",
          "gemini-3.6-flash",
          "gemini-3.8-flash",
      ],
      index=0,
  )

  auto_search_enabled = st.toggle(
      "🤖 Bật tự động tìm kiếm mạng khi chat",
      value=True,
      help=(
          "AI sẽ tự nhận biết câu hỏi cần tin tức mới để tự lên mạng tra cứu."
      ),
  )

  st.divider()
  st.subheader("🧬 Trí nhớ dài hạn (Cố định)")
  st.session_state.long_term_memory = st.text_area(
      "Thông tin AI luôn phải nhớ về bạn:",
      value=st.session_state.long_term_memory,
      placeholder=(
          "Ví dụ: Tôi tên Phương, làm việc tại TP.HCM. Luôn trả lời ngắn gọn,"
          " xưng hô thân thiện..."
      ),
      height=100,
  )

  with st.expander("🛠️ Chỉnh sửa Luật chơi (System Prompt)"):
    system_prompt = st.text_area(
        "Vai trò của AI:",
        value=(
            "Bạn là trợ lý AI cá nhân thông minh, sắc bén. Luôn trả lời rõ"
            " ràng, có cấu trúc gạch đầu dòng. Khi dùng thông tin từ Internet,"
            " hãy trích dẫn nguồn, [2]... và liệt kê link ở cuối bài."
        ),
        height=120,
    )

  st.divider()
  st.subheader("📁 Nạp Tài Liệu & Hình Ảnh")
  uploaded_files = st.file_uploader(
      "Tải lên Ảnh, Word, Excel, PDF, TXT, CSV, Code:",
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
          wb = openpyxl.load_workbook(file, data_only=True)
          excel_text = []
          for sheet in wb.sheetnames:
            excel_text.append(f"[Sheet: {sheet}]")
            ws = wb[sheet]
            for row in ws.iter_rows(values_only=True):
              row_vals = [str(c) if c is not None else "" for c in row]
              if any(row_vals):
                excel_text.append(" | ".join(row_vals))
          doc_context += (
              f"\n--- FILE EXCEL: {file.name} ---\n"
              + "\n".join(excel_text)
              + "\n"
          )
        else:
          text = file.getvalue().decode("utf-8", errors="ignore")
          doc_context += f"\n--- FILE: {file.name} ---\n{text}\n"
      except Exception as exc:
        st.error(f"Lỗi đọc file {file.name}: {exc}")

    if doc_context:
      st.success(f"📄 Đã nạp văn bản ({len(doc_context):,} ký tự)")
    if uploaded_images:
      st.success(f"🖼️ Đã nạp {len(uploaded_images)} hình ảnh")
      for img_name, img_obj in uploaded_images:
        st.image(img_obj, caption=img_name, use_container_width=True)

  st.divider()
  st.subheader("🌐 Đọc nhanh 1 Link Website")
  website_url_input = st.text_input(
      "Dán link cần đọc sâu:", placeholder="https://..."
  )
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

  if st.session_state.website_context:
    st.caption(f"Đang nhớ web: {st.session_state.website_title}")

  st.divider()
  if st.button("🗑️ Xóa lịch sử trò chuyện", use_container_width=True):
    st.session_state.messages = []
    st.rerun()
# -------------------- 6. HIỂN THỊ LỊCH SỬ & NÚT TẢI FILE --------------------
for idx, msg in enumerate(st.session_state.messages):
  with st.chat_message(msg["role"]):
    st.markdown(msg["content"])
    if msg["role"] == "assistant" and msg["content"]:
      col_dl1, col_dl2, _ = st.columns([1.5, 1.5, 5])
      with col_dl1:
        st.download_button(
            label="📥 Tải file Word (.docx)",
            data=create_word_file(msg["content"]),
            file_name=f"tro_ly_ai_{idx}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key=f"dl_docx_{idx}",
        )
      with col_dl2:
        st.download_button(
            label="📄 Tải file Text (.txt)",
            data=msg["content"].encode("utf-8"),
            file_name=f"tro_ly_ai_{idx}.txt",
            mime="text/plain",
            key=f"dl_txt_{idx}",
        )

# -------------------- 7. XỬ LÝ CHAT THÔNG MINH --------------------
if user_input := st.chat_input(
    "Hỏi bất cứ điều gì (AI sẽ tự tra cứu mạng nếu cần)..."
):
  st.session_state.messages.append({"role": "user", "content": user_input})
  with st.chat_message("user"):
    st.markdown(user_input)

  client = genai.Client(api_key=api_key)
  backup_models = [
      model_choice,
      "gemini-2.5-flash-lite",
      "gemini-2.5-flash",
      "gemini-3.6-flash",
      "gemini-3.8-flash",
  ]
  models_to_try = list(dict.fromkeys(backup_models))

  # BƯỚC A: TỰ ĐỘNG QUYẾT ĐỊNH CÓ CẦN TÌM KIẾM MẠNG HAY KHÔNG (AGENTIC ROUTER)
  auto_sources_text = ""
  if auto_search_enabled and not doc_context and not uploaded_images:
    with st.status(
        "🧠 AI đang đánh giá nhu cầu tra cứu Internet...", expanded=False
    ) as status:
      try:
        router_prompt = (
            f"Thời gian hiện tại: {get_vietnam_time_str()}.\n"
            f"Câu hỏi người dùng: '{user_input}'\n"
            "Nếu câu hỏi cần thông tin thời sự, giá cả, thời tiết, sự kiện mới,"
            " quy định pháp luật, hoặc dữ kiện thực tế trên Internet để trả lời"
            " chính xác, hãy trả về DUY NHẤT cụm từ khóa tìm kiếm Google ngắn"
            " gọn (tối đa 8 từ). Nếu chỉ là chào hỏi, viết lách, dịch thuật,"
            " giải toán hoặc trò chuyện thông thường, hãy trả về đúng chữ:"
            " NO_SEARCH"
        )
        router_res = client.models.generate_content(
            model="gemini-2.5-flash-lite",
            contents=router_prompt,
        )
        decision = (router_res.text or "").strip()

        if decision and "NO_SEARCH" not in decision.upper():
          status.update(label=f"🔎 Đang tự động tìm kiếm mạng: '{decision}'...")
          found_sources, _ = collect_search_sources(decision, max_results=4)
          if found_sources:
            auto_sources_text = format_sources_for_ai(found_sources)
            status.update(
                label=f"✅ Đã đọc xong {len(found_sources)} nguồn từ Internet!",
                state="complete",
            )
          else:
            status.update(
                label="⚠️ Không tìm thấy nguồn web phù hợp, dùng kiến thức sẵn có.",
                state="complete",
            )
        else:
          status.update(
              label="💡 Trả lời trực tiếp bằng tư duy AI (không cần tìm mạng).",
              state="complete",
          )
      except Exception:
        status.update(label="⚡ Chuyển sang trả lời trực tiếp.", state="complete")

  # BƯỚC B: TỔNG HỢP TOÀN BỘ NGỮ CẢNH & TRÍ NHỚ VÀO NÃO AI
  full_instruction = (
      f"{system_prompt}\n\n"
      f"--- THỜI GIAN THỰC ---\nHiện tại là: {get_vietnam_time_str()}.\n"
  )

  if st.session_state.long_term_memory.strip():
    full_instruction += (
        "\n--- TRÍ NHỚ DÀI HẠN VỀ NGƯỜI DÙNG ---\n"
        + st.session_state.long_term_memory.strip()
        + "\n"
    )

  if doc_context:
    full_instruction += (
        "\n--- TÀI LIỆU NGƯỜI DÙNG ĐÃ TẢI LÊN ---\n"
        + doc_context[:100000]
        + "\n"
    )

  if st.session_state.website_context:
    full_instruction += (
        f"\n--- WEBSITE ĐANG ĐỌC ({st.session_state.website_url}) ---\n"
        + st.session_state.website_context
        + "\n"
    )

  if auto_sources_text:
    full_instruction += (
        "\n--- DỮ LIỆU TÌM KIẾM INTERNET TỰ ĐỘNG ---\n"
        "Hãy tổng hợp thông tin từ các nguồn dưới đây để trả lời chính xác. "
        "Gắn trích dẫn, [2]... vào câu trả lời và liệt kê 'Nguồn tham khảo'"
        " kèm URL ở cuối.\n"
        + auto_sources_text
    )

  # BƯỚC C: CHUẨN BỊ LỊCH SỬ CHAT + HÌNH ẢNH (NẾU CÓ)
  chat_history = []
  for i, message in enumerate(st.session_state.messages):
    role = "user" if message["role"] == "user" else "model"
    parts = [types.Part.from_text(text=message["content"])]

    # Đính kèm hình ảnh vào tin nhắn mới nhất của người dùng
    if i == len(st.session_state.messages) - 1 and role == "user" and uploaded_images:
      for _, img_obj in uploaded_images:
        img_byte_arr = BytesIO()
        img_obj.save(img_byte_arr, format="PNG")
        parts.append(
            types.Part.from_bytes(
                data=img_byte_arr.getvalue(), mime_type="image/png"
            )
        )

    chat_history.append(types.Content(role=role, parts=parts))

  # BƯỚC D: GỌI AI VỚI CƠ CHẾ XOAY VÒNG MODEL CHỐNG LỖI 429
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
                system_instruction=full_instruction,
                temperature=0.4,
            ),
        )

        for chunk in response_stream:
          if chunk.text:
            full_response += chunk.text
            response_placeholder.markdown(full_response + "▌")

        final_text = full_response or "AI không trả về nội dung."
        response_placeholder.markdown(final_text)

        if current_model != model_choice:
          st.caption(f"⚡ Đã tự động dùng model dự phòng: **{current_model}**")

        st.session_state.messages.append({
            "role": "assistant",
            "content": final_text,
        })
        success = True
        st.rerun()  # Tải lại nhẹ để hiện nút tải file Word ngay bên dưới câu trả lời

      except Exception as exc:
        last_error = str(exc)
        if (
            "429" in last_error
            or "RESOURCE_EXHAUSTED" in last_error
            or "404" in last_error
        ):
          continue
        else:
          st.error(f"Lỗi hệ thống: {exc}")
          break

    if not success and (
        "429" in last_error or "RESOURCE_EXHAUSTED" in last_error
    ):
      st.error(
          "⚠️ Tất cả các mô hình miễn phí hôm nay đều đã hết lượt. Vui lòng"
          " đợi vài tiếng để hồi lượt!"
      )