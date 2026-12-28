import streamlit as st
from google import genai
from google.genai import types
from pypdf import PdfReader
import docx
import pandas as pd
from datetime import datetime

# 1. Cấu hình trang giao diện
st.set_page_config(page_title="Trợ Lý AI Cá Nhân", page_icon="🧠", layout="wide")

# 2. Tính năng 1: Khóa mật khẩu bảo vệ ứng dụng
def check_password():
    app_password = None
    try:
        if "APP_PASSWORD" in st.secrets:
            app_password = st.secrets["APP_PASSWORD"]
    except Exception:
        pass

    # Nếu không cài APP_PASSWORD trong Secrets thì cho vào thẳng
    if not app_password:
        return True

    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 Đăng nhập Trợ Lý AI")
    with st.form("login_form"):
        pwd = st.text_input("Nhập mật khẩu truy cập:", type="password")
        submit = st.form_submit_button("Đăng nhập")
        if submit:
            if pwd == app_password:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("❌ Mật khẩu không chính xác!")
    return False

if not check_password():
    st.stop()

# 3. Giao diện chính sau khi đăng nhập thành công
st.title("🧠 Trợ Lý AI Thông Minh (Pro)")

# Hàm trích xuất văn bản từ nhiều loại file (Tính năng 3)
def extract_text_from_file(uploaded_file):
    file_name = uploaded_file.name.lower()
    text = ""
    try:
        if file_name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            for page in reader.pages:
                text += (page.extract_text() or "") + "\n"
        elif file_name.endswith(".docx"):
            doc = docx.Document(uploaded_file)
            text = "\n".join([para.text for para in doc.paragraphs])
        elif file_name.endswith((".xlsx", ".xls")):
            excel_data = pd.read_excel(uploaded_file, sheet_name=None)
            for sheet_name, df in excel_data.items():
                text += f"\n--- Sheet: {sheet_name} ---\n"
                text += df.to_csv(index=False)
        elif file_name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
            text = df.to_csv(index=False)
        else:
            text = uploaded_file.read().decode("utf-8", errors="ignore")
    except Exception as e:
        st.error(f"Lỗi đọc file {uploaded_file.name}: {e}")
    return text

# Hàm tạo nội dung xuất file lịch sử chat (Tính năng 2)
def format_chat_history(messages):
    export_lines = [f"# LỊCH SỬ TRÒ CHUYỆN AI ({datetime.now().strftime('%d/%m/%Y %H:%M')})\n"]
    for msg in messages:
        role_label = "👤 **Bạn**" if msg["role"] == "user" else "🧠 **Trợ lý AI**"
        export_lines.append(f"### {role_label}\n{msg['content']}\n\n---\n")
    return "\n".join(export_lines)

# 4. Thanh bên (Sidebar)
with st.sidebar:
    st.header("⚙️ Cấu hình Bộ Não")
    
    api_key = None
    try:
        if "GEMINI_API_KEY" in st.secrets:
            api_key = st.secrets["GEMINI_API_KEY"]
            st.success("✅ Đã kết nối API Key từ Secrets")
    except Exception:
        pass

    if not api_key:
        api_key = st.text_input("Nhập Gemini API Key:", type="password")
    
    model_choice = st.selectbox(
        "Chọn mô hình xử lý:",
        ["gemini-2.5-flash", "gemini-2.5-pro"],
        index=0
    )
    
    system_prompt = st.text_area(
        "Vai trò & Luật chơi của AI:",
        value=(
            "Bạn là một trợ lý AI thông minh, tư duy logic sắc bén. "
            "Luôn trả lời đi thẳng vào trọng tâm, rõ ràng, có cấu trúc gạch đầu dòng. "
            "Nếu người dùng cung cấp tài liệu, hãy ưu tiên bám sát nội dung tài liệu đó và không tự ý bịa đặt thông tin."
        ),
        height=140
    )
    
    st.divider()
    st.subheader("📁 Nạp kiến thức (Đa định dạng)")
    uploaded_files = st.file_uploader(
        "Hỗ trợ PDF, Word, Excel, CSV, TXT, Code",
        type=["pdf", "docx", "xlsx", "xls", "csv", "txt", "py", "md"],
        accept_multiple_files=True
    )
    
    doc_context = ""
    if uploaded_files:
        for file in uploaded_files:
            extracted = extract_text_from_file(file)
            if extracted:
                doc_context += f"\n=== TÀI LIỆU: {file.name} ===\n{extracted}\n"
        st.success(f"Đã nạp {len(uploaded_files)} file ({len(doc_context):,} ký tự)")

    st.divider()
    st.subheader("💾 Quản lý hội thoại")
    
    if "messages" not in st.session_state:
        st.session_state.messages = []

    # Nút tải lịch sử chat về máy
    if st.session_state.messages:
        chat_md = format_chat_history(st.session_state.messages)
        st.download_button(
            label="📥 Tải lịch sử chat (.md)",
            data=chat_md,
            file_name=f"chat_ai_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
            mime="text/markdown",
            use_container_width=True
        )

    if st.button("🗑️ Xóa lịch sử trò chuyện", use_container_width=True):
        st.session_state.messages = []
        st.rerun()

    if st.session_state.get("authenticated", False):
        if st.button("🚪 Đăng xuất", use_container_width=True):
            st.session_state.authenticated = False
            st.rerun()

# 5. Hiển thị lịch sử tin nhắn
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# 6. Xử lý hội thoại chính
if user_input := st.chat_input("Nhập câu hỏi hoặc yêu cầu phân tích tài liệu..."):
    if not api_key:
        st.warning("⚠️ Vui lòng cấu hình GEMINI_API_KEY trong Secrets hoặc nhập ở thanh bên trái!")
        st.stop()

    st.session_state.messages.append({"role": "user", "content": user_input})
    with st.chat_message("user"):
        st.markdown(user_input)

    client = genai.Client(api_key=api_key)

    full_instruction = system_prompt
    if doc_context:
        # Mở rộng giới hạn ký tự lên 250,000 ký tự nhờ ngữ cảnh lớn của Gemini 2.5
        full_instruction += f"\n\n--- DỮ LIỆU TÀI LIỆU THAM KHẢO ---\n{doc_context[:250000]}"

    chat_history = []
    for m in st.session_state.messages:
        role = "user" if m["role"] == "user" else "model"
        chat_history.append(
            types.Content(role=role, parts=[types.Part.from_text(text=m["content"])])
        )

    with st.chat_message("assistant"):
        response_placeholder = st.empty()
        full_response = ""
        try:
            response_stream = client.models.generate_content_stream(
                model=model_choice,
                contents=chat_history,
                config=types.GenerateContentConfig(
                    system_instruction=full_instruction,
                    temperature=0.4,
                )
            )
            for chunk in response_stream:
                if chunk.text:
                    full_response += chunk.text
                    response_placeholder.markdown(full_response + "▌")
            response_placeholder.markdown(full_response)
            
            st.session_state.messages.append({"role": "assistant", "content": full_response})
            # Rerun nhẹ để cập nhật ngay nút tải lịch sử chat ở thanh bên
            st.rerun()
            
        except Exception as e:
            st.error(f"Lỗi khi gọi API: {e}")
