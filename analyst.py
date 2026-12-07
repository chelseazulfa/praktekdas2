"""Analisis perkuliahan berbasis Streamlit. Jalankan: python analyst.py."""
import hashlib
import json
import re
import subprocess
import sys
import urllib.request
from pathlib import Path
from types import SimpleNamespace

import streamlit as st
from openpyxl import load_workbook
from streamlit.runtime.scriptrunner import get_script_run_ctx


def fail(message):
    raise ValueError(message)


def parse_intent(raw):
    data = json.loads(raw)
    intent = data.get("intent") if isinstance(data, dict) else None
    if not isinstance(intent, str):
        raise ValueError("Respons harus berupa objek JSON dengan intent berupa teks.")
    # Model kecil terkadang menambahkan deskripsi setelah nama kategori.
    match = re.fullmatch(r"(prediksi|dukungan|evaluasi|sebab|lain)(?:\s+untuk\s+.+)?", intent.strip().lower())
    if match is None:
        raise ValueError(f"Kategori intent tidak dikenal: {intent!r}.")
    return match.group(1)


def analyze(student_id, model=None, question="Bagaimana prediksi kelulusan saya?"):
    a = SimpleNamespace(id=student_id, model=model, tanya=question)
    path = Path(__file__).resolve().with_name("Perkuliahan.xlsx")
    book = load_workbook(path, read_only=True, data_only=True)
    features = ("Kehadiran", "Tugas", "UTS")
    def read(sheet):
        it = iter(book[sheet].values)
        names = next(it)
        rows = []
        for number, values in enumerate(it, 2):
            if all(v is None for v in values):
                continue
            row = dict(zip(names, values))
            row["sumber"] = f"{sheet}!A{number}:D{number}" if sheet == "Aktif" else f"{sheet}!A{number}:E{number}"
            for col in features + (() if sheet == "Aktif" else ("NilaiAkhir",)):
                if not isinstance(row[col], (int, float)) or not 0 <= row[col] <= 100:
                    fail(f"Periksa nilai 0–100 pada {sheet}, baris {number}, kolom {col}.")
            rows.append(row)
        return rows
    try:
        train, test, active = [read(s) for s in ("Historis", "Uji", "Aktif")]
    finally:
        book.close()
    ids = [r["ID"] for r in train + test + active]
    if len(train)<3 or not test or len(set(ids)) != len(ids) or not all(ids):
        fail("Perlu minimal tiga baris historis, satu baris uji, dan ID unik terisi.")
    if not active:
        fail("Lembar Aktif kosong. Isi data mahasiswa pada Perkuliahan.xlsx terlebih dahulu.")
    if a.id is None:
        a.id = str(active[0]["ID"])
        print(f"ID tidak diberikan; menggunakan mahasiswa pertama: {a.id}.")
    student = next((r for r in active if str(r["ID"]) == a.id), None)
    if student is None:
        fail("ID tidak ditemukan. Pilih ID pada lembar Aktif: " + ", ".join(str(r["ID"]) for r in active))
    def label(row):
        return "Lulus" if row["NilaiAkhir"] >= 60 else "Belum lulus"
    def predict(target):
        pool = []
        for r in train:
            delta = [abs(r[c] - target[c]) for c in features]
            pool.append(dict(**r, selisih=delta, jarak=sum(delta), label=label(r)))
        nearest = sorted(pool, key=lambda r:(r["jarak"],r["ID"]))[:3]
        votes = sum(r["label"] == "Lulus" for r in nearest)
        return ("Lulus" if votes >= 2 else "Belum lulus"), nearest, votes
    result, near, votes = predict(student)
    checks = [dict(id=r["ID"], sumber=r["sumber"], prediksi=predict(r)[0], aktual=label(r)) for r in test]
    correct = sum(c["prediksi"] == c["aktual"] for c in checks)
    low = min(features, key=lambda c: student[c])
    actions = {"Kehadiran":"diskusikan hambatan mengikuti perkuliahan", "Tugas":"tinjau satu tugas dan rubriknya bersama dosen", "UTS":"bahas kembali soal UTS yang belum dikuasai"}
    e = {
        "profil": dict(sumber=student, teks=", ".join(f"{k} {student[k]}" for k in features) + "."),
        "prediksi": dict(tetangga=near, suara_lulus=votes, teks=f"Prediksi {result}. {votes} dari 3 data historis lulus."),
        "dukungan": dict(dasar="profil", aturan="Indikator terendah; seri mengikuti urutan Kehadiran, Tugas, UTS.", teks=f"Usulan diskusi: {actions[low]}."),
        "evaluasi": dict(hasil=checks, teks=f"Prediksi cocok pada {correct} dari {len(test)} kasus uji."),
        "batas": dict(kolom=list(features), teks="Data yang tersedia belum menjelaskan penyebab pribadi atau memastikan hasil akhir mahasiswa.")
    }
    routes = {"prediksi":["profil","prediksi"], "dukungan":["profil","dukungan"], "evaluasi":["evaluasi"], "sebab":["batas"], "lain":[]}
    trace = dict(id=a.id, berkas=path.name, sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
                 pertanyaan=a.tanya, model=a.model, aturan="KNN k=3; jarak Manhattan; seri jarak menurut ID; label nilai akhir >=60",
                 bukti=e, status="perhitungan_lokal")
    keys = ["profil","prediksi","dukungan","evaluasi"]
    if a.model:
        keys = []
        prompt = ("Pilih intent: prediksi untuk perkiraan lulus, dukungan untuk saran belajar, evaluasi untuk kinerja model, "
                  "sebab untuk pertanyaan penyebab pribadi atau kepastian hasil, lain untuk pertanyaan lain. "
                  'Nilai intent harus tepat salah satu: prediksi, dukungan, evaluasi, sebab, lain. '
                  'Jangan sertakan deskripsi dalam nilai intent. Contoh: {"intent":"prediksi"}. Pertanyaan: ' + a.tanya)
        try:
            payload=dict(model=a.model, messages=[dict(role="user",content=prompt)],stream=False,format="json",options={"temperature":0})
            req=urllib.request.Request("http://localhost:11434/api/chat",data=json.dumps(payload).encode(),headers={"Content-Type":"application/json"})
            with urllib.request.urlopen(req,timeout=120) as response:
                raw=json.load(response)["message"]["content"]
            trace["respons_llm"]=raw
            keys=routes[parse_intent(raw)]
            trace["status"]="terjawab" if keys else "di_luar_cakupan"
        except OSError as err:
            trace.update(status="gagal",jenis_error="koneksi",detail=str(err))
        except (ValueError,TypeError,KeyError) as err:
            trace.update(status="gagal",jenis_error="respons",detail=str(err))
    trace["jawaban"]=[dict(teks=e[k]["teks"],bukti=k) for k in keys]
    return trace


def main():
    st.set_page_config(page_title="Analyst Perkuliahan", page_icon="??", layout="wide")
    st.title("Analyst Perkuliahan")
    st.caption("Prediksi kelulusan berdasarkan Kehadiran, Tugas, dan UTS.")
    path = Path(__file__).resolve().with_name("Perkuliahan.xlsx")
    try:
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            rows = list(book["Aktif"].values)
            id_column = rows[0].index("ID")
            ids = [str(row[id_column]) for row in rows[1:] if row[id_column] is not None]
        finally:
            book.close()
        if not ids:
            raise ValueError("Lembar Aktif kosong. Isi data mahasiswa terlebih dahulu.")
    except (OSError, KeyError, ValueError, IndexError) as err:
        st.error(f"Data Perkuliahan.xlsx tidak dapat dibaca: {err}")
        st.stop()

    with st.sidebar:
        st.header("Pengaturan analisis")
        student_id = st.selectbox("Mahasiswa (ID)", ids)
        st.caption("ID diambil dari sheet Aktif pada Perkuliahan.xlsx.")
        use_model = st.checkbox("Gunakan Ollama untuk pertanyaan", value=False)
        model = st.text_input("Model Ollama", value="qwen2.5:1.5b", disabled=not use_model)

    try:
        trace = analyze(student_id)
    except (OSError, KeyError, ValueError, TypeError) as err:
        st.error(f"Analisis gagal: {err}")
        st.stop()

    evidence = trace["bukti"]
    profile = evidence["profil"]["sumber"]
    for column, feature in zip(st.columns(3), ("Kehadiran", "Tugas", "UTS")):
        column.metric(feature, profile[feature])
    st.subheader("Hasil prediksi")
    st.info(evidence["prediksi"]["teks"])
    st.write(evidence["dukungan"]["teks"])
    st.caption(evidence["batas"]["teks"])
    with st.expander("Dasar prediksi dan evaluasi"):
        st.write("Tiga mahasiswa historis dengan jarak nilai terdekat:")
        st.dataframe(evidence["prediksi"]["tetangga"], hide_index=True, width="stretch")
        st.write(evidence["evaluasi"]["teks"])
        st.dataframe(evidence["evaluasi"]["hasil"], hide_index=True, width="stretch")
        st.caption(trace["aturan"])

    # Simpan jawaban hanya untuk mahasiswa dan pengaturan yang sedang dipilih.
    context = (student_id, use_model, model)
    if st.session_state.get("context") != context:
        st.session_state.context = context
        st.session_state.pop("answer_trace", None)
    with st.form("question_form"):
        question = st.text_input("Pertanyaan", value="Bagaimana prediksi kelulusan saya?")
        submitted = st.form_submit_button("Analisis pertanyaan")
    if submitted:
        with st.spinner("Menganalisis pertanyaan..."):
            st.session_state.answer_trace = analyze(student_id, model if use_model else None, question)
    answer = st.session_state.get("answer_trace")
    if answer:
        if answer["status"] == "gagal":
            if answer.get("jenis_error") == "respons":
                st.error(f"Format jawaban Ollama tidak valid. Coba kirim ulang pertanyaan. {answer.get('detail', '')}")
            else:
                st.error(f"Permintaan Ollama gagal. Periksa layanan dan nama model. {answer.get('detail', '')}")
        elif answer["status"] == "di_luar_cakupan":
            st.info("Pertanyaan di luar cakupan analisis perkuliahan.")
        else:
            for item in answer["jawaban"]:
                st.write(item["teks"])
        trace = answer
    if not use_model:
        st.caption("Mode lokal menampilkan ringkasan lengkap. Aktifkan Ollama untuk memilih jawaban sesuai pertanyaan.")
    st.download_button("Unduh hasil analisis (JSON)", json.dumps(trace, indent=2, ensure_ascii=False),
                       file_name=f"analisis-{student_id}.json", mime="application/json")


if __name__ == "__main__":
    if get_script_run_ctx(suppress_warning=True) is None:
        subprocess.run([sys.executable, "-m", "streamlit", "run", str(Path(__file__).resolve())], check=True)
    else:
        main()
        