from flask import Flask, render_template_string, request, redirect, url_for, send_from_directory, flash
import os
from docx import Document
from pptx import Presentation
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

app = Flask(__name__)
app.secret_key = "merge_sort_secret_key"

OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ---------- Helper Functions ----------

def explain_code(code_text):
    """
    Generates a line-by-line explanation for Python code.
    """
    explanations = []
    lines = code_text.splitlines()
    for i, line in enumerate(lines, start=1):
        stripped = line.strip()
        if stripped.startswith("def "):
            explanations.append(f"Line {i}: This line defines a function: {stripped}")
        elif stripped.startswith("if "):
            explanations.append(f"Line {i}: Conditional statement: {stripped}")
        elif stripped.startswith("elif "):
            explanations.append(f"Line {i}: Else-if condition: {stripped}")
        elif stripped.startswith("else:"):
            explanations.append(f"Line {i}: Else block")
        elif stripped.startswith("for "):
            explanations.append(f"Line {i}: For loop iteration: {stripped}")
        elif stripped.startswith("while "):
            explanations.append(f"Line {i}: While loop iteration: {stripped}")
        elif stripped.startswith("return "):
            explanations.append(f"Line {i}: Returns a value from the function: {stripped}")
        elif stripped.startswith("#"):
            explanations.append(f"Line {i}: Comment: {stripped}")
        elif stripped == "":
            explanations.append(f"Line {i}: Empty line for readability")
        else:
            explanations.append(f"Line {i}: Executes: {stripped}")
    return "\n\n".join(explanations)


def generate_docx(file_path, code_text, explanation):
    doc = Document()
    doc.add_heading("🖥 Original Code", level=1)
    doc.add_paragraph(code_text)
    doc.add_heading("📖 Line-by-Line Explanation", level=1)
    doc.add_paragraph(explanation)
    doc.save(file_path)


def generate_pdf(file_path, code_text, explanation):
    c = canvas.Canvas(file_path, pagesize=letter)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, 800, "🖥 Original Code")
    c.setFont("Helvetica", 12)
    y = 780
    for line in code_text.splitlines():
        if y < 50:
            c.showPage()
            c.setFont("Helvetica", 12)
            y = 750
        c.drawString(50, y, line)
        y -= 15

    c.showPage()
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, 800, "📖 Line-by-Line Explanation")
    c.setFont("Helvetica", 12)
    y = 780
    for line in explanation.splitlines():
        if y < 50:
            c.showPage()
            c.setFont("Helvetica", 12)
            y = 750
        c.drawString(50, y, line)
        y -= 15
    c.save()


def generate_pptx(file_path, code_text, explanation):
    prs = Presentation()
    code_slide = prs.slides.add_slide(prs.slide_layouts[1])
    code_slide.shapes.title.text = "🖥 Original Code"
    code_slide.placeholders[1].text = code_text

    lines = explanation.splitlines()
    chunk_size = 15
    for i in range(0, len(lines), chunk_size):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "📖 Line-by-Line Explanation"
        slide.placeholders[1].text = "\n".join(lines[i:i+chunk_size])

    prs.save(file_path)


# ---------- Routes ----------

@app.route("/")
def index():
    files = os.listdir(OUTPUT_DIR)
    return render_template_string("""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>🧠 Merge Sort Documentation Generator</title>
<script src="https://cdn.tailwindcss.com"></script>
<style>
body { background: linear-gradient(135deg,#E3F2FD,#F3E5F5); }
textarea { font-family: monospace; font-size: 0.9rem; }
.card { background:white; border-radius:1rem; box-shadow:0 5px 20px rgba(0,0,0,0.1); padding:1.5rem; }
.toast { animation: slideDownFade 0.5s ease-out; }
</style>
</head>
<body class="min-h-screen p-6 flex flex-col items-center text-gray-800">
<h1 class="text-3xl font-bold mb-6 text-indigo-700">📘 Merge Sort Documentation Generator</h1>

<div class="grid lg:grid-cols-2 gap-8 w-full max-w-6xl">
  <div class="card">
    <form method="post" action="/generate" class="space-y-4">
      <label class="block text-sm font-semibold">📁 File Name</label>
      <input type="text" name="file_name" value="MergeSort" class="w-full border p-2 rounded-lg focus:ring-2 focus:ring-indigo-400">

      <label class="block text-sm font-semibold mt-3">📦 Output Formats</label>
      <div class="flex space-x-4">
        <label><input type="checkbox" name="formats" value="docx" checked> DOCX</label>
        <label><input type="checkbox" name="formats" value="pdf" checked> PDF</label>
        <label><input type="checkbox" name="formats" value="pptx" checked> PPTX</label>
      </div>

      <label class="block text-sm font-semibold mt-3">💻 Python Code</label>
      <textarea name="code_text" rows="10" class="w-full border p-2 rounded-lg" id="codeText">def merge_sort(arr):
    if len(arr) > 1:
        mid = len(arr)//2
        left = arr[:mid]
        right = arr[mid:]
        merge_sort(left)
        merge_sort(right)
        i = j = k = 0
        while i < len(left) and j < len(right):
            if left[i] < right[j]:
                arr[k] = left[i]
                i += 1
            else:
                arr[k] = right[j]
                j += 1
            k += 1
        while i < len(left):
            arr[k] = left[i]
            i += 1
            k += 1
        while j < len(right):
            arr[k] = right[j]
            j += 1
            k += 1
</textarea>
      <button class="w-full bg-indigo-600 hover:bg-indigo-700 text-white py-2 rounded-lg text-lg font-semibold">
        🚀 Generate Files
      </button>
    </form>
  </div>

  <div class="card">
    <h2 class="text-xl font-semibold mb-4">📂 Generated Files</h2>
    {% if files %}
      <ul class="space-y-2">
      {% for f in files %}
        <li class="flex justify-between items-center bg-gray-50 p-2 rounded">
          <span>📄 {{f}}</span>
          <div class="space-x-2">
            {% if f.endswith('.docx') or f.endswith('.pptx') %}
              <a href="/edit/{{f}}" class="text-blue-600 hover:underline">✏️ Edit</a>
            {% endif %}
            <a href="/download/{{f}}" class="text-indigo-600 hover:underline">⬇ Download</a>
            <a href="/delete/{{f}}" class="text-red-600 hover:underline">🗑 Delete</a>
          </div>
        </li>
      {% endfor %}
      </ul>
    {% else %}
      <p class="text-gray-500">No files generated yet.</p>
    {% endif %}
  </div>
</div>
</body>
</html>
""", files=files)


@app.route("/generate", methods=["POST"])
def generate():
    file_name = request.form.get("file_name", "MergeSort")
    formats = request.form.getlist("formats")
    code_text = request.form.get("code_text", "")

    explained_text = explain_code(code_text)

    for ext in formats:
        path = os.path.join(OUTPUT_DIR, f"{file_name}.{ext}")
        if ext == "docx":
            generate_docx(path, code_text, explained_text)
        elif ext == "pdf":
            generate_pdf(path, code_text, explained_text)
        elif ext == "pptx":
            generate_pptx(path, code_text, explained_text)

    flash(f"✅ Successfully generated: {', '.join(formats)} files with detailed explanation!")
    return redirect(url_for("index"))


@app.route("/edit/<filename>", methods=["GET", "POST"])
def edit(filename):
    """Route to edit content for docx or pptx before regenerating."""
    path = os.path.join(OUTPUT_DIR, filename)
    if request.method == "POST":
        code_text = request.form.get("code_text", "")
        explanation = request.form.get("explanation", "")
        if filename.endswith(".docx"):
            generate_docx(path, code_text, explanation)
        elif filename.endswith(".pptx"):
            generate_pptx(path, code_text, explanation)
        flash(f"✅ {filename} updated successfully!")
        return redirect(url_for("index"))

    # default values (blank for edit form)
    return render_template_string("""
    <html>
    <head>
      <title>✏️ Edit {{filename}}</title>
      <script src="https://cdn.tailwindcss.com"></script>
    </head>
    <body class="bg-gray-100 p-8">
      <div class="max-w-3xl mx-auto bg-white rounded-xl shadow-lg p-6">
        <h2 class="text-2xl font-semibold mb-4">✏️ Edit File: {{filename}}</h2>
        <form method="POST">
          <label class="block font-semibold mb-1">💻 Code Text</label>
          <textarea name="code_text" rows="8" class="w-full border p-2 rounded mb-4" placeholder="Enter updated Python code..."></textarea>

          <label class="block font-semibold mb-1">📖 Explanation Text</label>
          <textarea name="explanation" rows="8" class="w-full border p-2 rounded mb-4" placeholder="Enter updated explanation..."></textarea>

          <button class="bg-indigo-600 text-white px-6 py-2 rounded hover:bg-indigo-700">💾 Save Changes</button>
          <a href="/" class="ml-4 text-gray-600 hover:underline">⬅ Back</a>
        </form>
      </div>
    </body>
    </html>
    """, filename=filename)


@app.route("/download/<filename>")
def download(filename):
    flash(f"⬇ Download started: {filename}")
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


@app.route("/delete/<filename>")
def delete(filename):
    path = os.path.join(OUTPUT_DIR, filename)
    if os.path.exists(path):
        os.remove(path)
        flash(f"🗑 Deleted file: {filename}")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True)
