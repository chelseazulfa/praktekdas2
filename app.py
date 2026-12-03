import requests
import streamlit as st

MODEL = "qwen2.5:1.5b"
URL = "http://localhost:11434/api/chat"

st.title("Chatbot kelas LLM")
use_history = st.checkbox("Kirim riwayat", value=True)
if "chat" not in st.session_state:
    st.session_state.chat = []
history = st.session_state.chat
if st.button("Hapus percakapan"):
    history.clear()

for msg in history:
    st.chat_message(msg["role"]).write(msg["content"])

question = st.chat_input("Ketik pesan, lalu tekan Enter")
if question:
    user = {"role": "user", "content": question}
    messages = history + [user] if use_history else [user]
    st.chat_message("user").write(question)
    st.caption(f"Jumlah pesan yang dikirim: {len(messages)}")
    payload = {"model": MODEL, "messages": messages,
               "stream": False, "options": {"temperature": 0}}
    try:
        with st.spinner("Menunggu jawaban Ollama..."):
            response = requests.post(URL, json=payload, timeout=180)
            response.raise_for_status()
            answer = response.json()["message"]["content"]
    except (requests.RequestException, ValueError, KeyError) as err:
        st.error(f"Permintaan gagal. Periksa Ollama dan model. {err}")
    else:
        history.extend([user, {"role": "assistant", "content": answer}])
        st.chat_message("assistant").write(answer)
