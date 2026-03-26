from io import BytesIO

from flask import Flask, jsonify, make_response, render_template, request, send_file

from services.document_service import ValidationError, build_document


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024


def _apply_cors(response):
    origin = request.headers.get("Origin")
    if origin in {"null", "http://127.0.0.1:5000", "http://localhost:5000"}:
        response.headers["Access-Control-Allow-Origin"] = origin
        response.headers["Vary"] = "Origin"
        response.headers["Access-Control-Allow-Headers"] = "Content-Type"
        response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    return response


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/health")
def health():
    return _apply_cors(jsonify({"status": "ok"}))


@app.route("/api/generate", methods=["POST", "OPTIONS"])
def generate():
    if request.method == "OPTIONS":
        return _apply_cors(make_response("", 204))

    payload = request.get_json(silent=True) or {}

    try:
        generated = build_document(payload)
    except ValidationError as exc:
        return _apply_cors(jsonify({"error": str(exc)})), 400
    except Exception:
        return _apply_cors(
            jsonify({"error": "Something went wrong while generating the file."})
        ), 500

    buffer = BytesIO(generated.content)
    buffer.seek(0)
    response = send_file(
        buffer,
        as_attachment=True,
        download_name=generated.filename,
        mimetype=generated.mimetype,
    )
    return _apply_cors(response)


if __name__ == "__main__":
    app.run(debug=True)
