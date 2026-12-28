from datetime import datetime
from zoneinfo import ZoneInfo
from google import genai
from google.genai import types
from pypdf import PdfReader
import streamlit as st

# 1. Cấu hình trang giao diện
st.set_page_config(page_title="Trợ Lý AI Cá Nhân", page_icon="🧠", layout="wide")


# --- HÀM LẤY THỜI GIAN CHUẨN VIỆT NAM ---
def get_vn_time():
  tz_vn = ZoneInfo("Asia/Ho_Chi_Minh")
  return datetime.now(tz_vn)


# --- ĐỒNG HỒ THỜI GIAN THỰC (TỰ NHẢY GIÂY MÀ KHÔNG LÀM MẤT LỊCH SỬ CHAT) ---
@st.fragment(run_every="1s")
def hien_thi_dong_ho():
  now = get_vn_time()
  st.info(
      "🕒 Thời gian hệ thống (Việt Nam):"
      f" **{now.strftime('%H:%M:%S - %d/%m/%Y')}**"
  )


# Tiêu đề và đồng hồ ở đầu trang
st.title("🧠 Trợ Lý AI Thông Minh (Có Trí Nhớ & Đọc Tài Liệu)")
hien_thi_dong_ho()

# 2. Thanh bên (Sidebar) để cấu hình bộ não AI
with st.sidebar:
  st.header("⚙️ Cấu hình Bộ Não")

  # Tự động lấy API Key từ Streamlit Secrets
  if "GEMINI_API_KEY" in st.secrets:
    api_key = st.secrets["GEMINI_API_KEY"]
    st.success("✅ Đã kết nối API Key tự động từ hệ thống!")
  else:
    api_key = st.text_input("Nhập Gemini API Key:", type="password")

  # Danh sách mô hình thế hệ 3.x chuẩn xác
  model_choice = st.selectbox(
      "Chọn mô hình xử lý:",
      ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-3.8-flash"],
      index=0,
  )

  system_prompt = st.text_area(
      "Vai trò & Luật chơi của AI (System Prompt):",
      value=(
          "Bạn là một trợ lý AI thông minh, tư duy logic sắc bén. "
          "Luôn trả lời đi thẳng vào trọng tâm, rõ ràng, có cấu trúc gạch đầu"
          " dòng. Nếu người dùng cung cấp tài liệu, hãy ưu tiên bám sát nội"
          " dung tài liệu đó và không tự ý bịa đặt thông tin."
      ),
      height=160,
  )

  st.divider()
  st.subheader("📁 Nạp kiến thức (Tài liệu)")
  uploaded_file = st.file_uploader(
      "Tải lên file PDF, TXT, CSV hoặc Python",
      type=["pdf", "txt", "csv", "py", "md"],
  )

  doc_context = ""
  if uploaded_file is not None:
    if uploaded_file.name.endswith(".pdf"):
      reader = PdfReader(uploaded_file)
      for page in reader.pages:
        doc_context += (page.extract_text() or "") + "\n"
    else:
      doc_context = uploaded_file.read().decode("utf-8", errors="ignore")
    st.success(
        f"Đã nạp xong: {uploaded_file.name} ({len(doc_context)} ký tự)"
    )

  if st.button("🗑️ Xóa lịch sử trò chuyện"):
    st.session_state.messages = []
    st.rerun()

# 3. Khởi tạo bộ nhớ hội thoại
if "messages" not in st.session_state:
  st.session_state.messages = []

# Hiển thị lại các tin nhắn cũ kèm dấu thời gian (nếu có)
for msg in st.session_state.messages:
  with st.chat_message(msg["role"]):
    if "time" in msg:
      st.caption(f"⏱️ {msg['time']}")
    st.markdown(msg["content"])

# 4. Xử lý khi người dùng nhập câu hỏi
if user_input := st.chat_input("Nhập câu hỏi hoặc yêu cầu cho AI..."):
  if not api_key:
    st.warning("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái trước khi chat!")
    st.stop()

  # Lấy mốc thời gian ngay lúc người dùng gửi tin nhắn
  current_time_obj = get_vn_time()
  current_time_str = current_time_obj.strftime("%H:%M:%S - %d/%m/%Y")

  # Lưu và hiển thị câu hỏi của người dùng
  st.session_state.messages.append(
      {"role": "user", "content": user_input, "time": current_time_str}
  )
  with st.chat_message("user"):
    st.caption(f"⏱️ {current_time_str}")
    st.markdown(user_input)

  # Khởi tạo client Gemini
  client = genai.Client(api_key=api_key)

  # Gộp thời gian thực + ngữ cảnh tài liệu vào chỉ dẫn hệ thống để AI nhận thức được thời gian
  full_instruction = (
      f"{system_prompt}\n\n[THÔNG TIN HỆ THỐNG: Thời gian thực hiện tại là"
      f" {current_time_str} (Múi giờ Việt Nam).]"
  )
  if doc_context:
    full_instruction += (
        "\n\n--- TÀI LIỆU THAM KHẢO NGƯỜI DÙNG CUNG CẤP"
        f" ---\n{doc_context[:100000]}"
    )

  # Chuyển đổi lịch sử chat sang định dạng của SDK google-genai
  chat_history = []
  for m in st.session_state.messages:
    role = "user" if m["role"] == "user" else "model"
    chat_history.append(
        types.Content(
            role=role, parts=[types.Part.from_text(text=m["content"])]
        )
    )

  # Gọi AI trả lời theo dạng Streaming (chữ chạy mượt mà)
  with st.chat_message("assistant"):
    ai_time_str = get_vn_time().strftime("%H:%M:%S - %d/%m/%Y")
    st.caption(f"⏱️ {ai_time_str}")
    response_placeholder = st.empty()
    full_response = ""
    try:
      response_stream = client.models.generate_content_stream(
          model=model_choice,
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
      response_placeholder.markdown(full_response)

      # Lưu câu trả lời của AI vào bộ nhớ kèm thời gian
      st.session_state.messages.append(
          {"role": "assistant", "content": full_response, "time": ai_time_str}
      )

    except Exception as e:
      st.error(f"Lỗi khi gọi API: {e}")
