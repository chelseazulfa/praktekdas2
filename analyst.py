"""Grounded Analyst untuk satu mata kuliah. Jalankan dari folder praktikum."""
import argparse
import hashlib
import json
import urllib.request
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook

p = argparse.ArgumentParser()
p.add_argument("id", help="ID pada lembar Aktif")
p.add_argument("--model")
p.add_argument("--tanya", default="Bagaimana prediksi kelulusan saya?")
a = p.parse_args()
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
                p.error(f"Periksa nilai 0–100 pada {sheet}, baris {number}, kolom {col}.")
        rows.append(row)
    return rows
train, test, active = [read(s) for s in ("Historis", "Uji", "Aktif")]
ids = [r["ID"] for r in train + test + active]
if len(train)<3 or not test or len(set(ids)) != len(ids) or not all(ids):
    p.error("Perlu minimal tiga baris historis, satu baris uji, dan ID unik terisi.")
student = next((r for r in active if r["ID"] == a.id), None)
if student is None:
    p.error("ID mahasiswa harus berasal dari lembar Aktif.")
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
    "prediksi": dict(tetangga=near, suara_lulus=votes, teks=f"Prediksi {result}. {votes} dari 3 tetangga historis lulus."),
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
              "Balas JSON dengan satu kunci intent. Pertanyaan: " + a.tanya)
    try:
        payload=dict(model=a.model, messages=[dict(role="user",content=prompt)],stream=False,format="json",options={"temperature":0})
        req=urllib.request.Request("http://localhost:11434/api/chat",data=json.dumps(payload).encode(),headers={"Content-Type":"application/json"})
        with urllib.request.urlopen(req,timeout=120) as response:
            raw=json.load(response)["message"]["content"]
        trace["respons_llm"]=raw
        keys=routes[json.loads(raw)["intent"]]
        trace["status"]="terjawab" if keys else "di_luar_cakupan"
    except (OSError,ValueError,TypeError,KeyError) as err:
        trace.update(status="gagal",detail=str(err))
trace["jawaban"]=[dict(teks=e[k]["teks"],bukti=k) for k in keys]
out=Path("trace-"+datetime.now().strftime("%Y%m%d-%H%M%S-%f")+".json")
out.write_text(json.dumps(trace,indent=2,ensure_ascii=False),encoding="utf-8")
print(out,trace["status"])
for c in trace["jawaban"]:
    print(c["teks"], "["+c["bukti"]+"]")
