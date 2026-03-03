from flask import Flask, request, jsonify
from faster_whisper import WhisperModel
import tempfile, os

app = Flask(__name__)

# اختر موديل:
# "base" سريع وخفيف
# "small" أدق شوي
model = WhisperModel("small", device="cpu", compute_type="int8")



@app.post("/transcribe")
def transcribe():
    if "file" not in request.files:
        return jsonify({"error": "missing file"}), 400

    f = request.files["file"]
    with tempfile.NamedTemporaryFile(delete=False, suffix=".wav") as tmp:
        f.save(tmp.name)
        path = tmp.name

    segments, info = model.transcribe(path, language=None)
    text = " ".join([seg.text.strip() for seg in segments]).strip()

    try:
        os.remove(path)
    except:
        pass

    return jsonify({"text": text})

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5055)
