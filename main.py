from flask import Flask, request, send_file
from pptx import Presentation
import tempfile
import os

app = Flask(__name__)

@app.route("/")
def home():
    return {
        "message": "PowerPoint Generator API",
        "endpoints": {
            "/generate": "POST - Generate PowerPoint from JSON"
        }
    }

@app.route("/generate", methods=["POST"])
def generate():
    data = request.get_json()
    prs = Presentation()

    for slide_data in data:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        title = slide.shapes.title
        content = slide.placeholders[1]
        title.text = slide_data.get("title", "Geen titel")
        content.text = "\n".join(slide_data.get("bullets", []))

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
    prs.save(tmp.name)

    return send_file(tmp.name, as_attachment=True, download_name="generated.pptx")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 3000))
    app.run(host="0.0.0.0", port=port)
