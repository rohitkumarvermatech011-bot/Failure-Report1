from flask import Flask, render_template_string, request, send_file
from werkzeug.utils import secure_filename
from pptx import Presentation
from pptx.util import Inches
import os
import io
from datetime import datetime

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# HTML template for the mobile-friendly form
HTML_FORM = """
<!doctype html>
<title>Failure Report Upload</title>
<h2>Failure Report Form</h2>
<form method=post enctype=multipart/form-data>
  Customer Name: <input type=text name=customer><br><br>
  Machine Details: <input type=text name=machine><br><br>
  Failure Description: <input type=text name=description><br><br>
  Breaker Name Plate Photo: <input type=file name=breaker><br><br>
  Job Site Photo: <input type=file name=jobsite><br><br>
  Working Condition Photo: <input type=file name=working><br><br>
  Failure Inspection Photo: <input type=file name=inspection><br><br>
  <input type=submit value=Generate>
</form>
"""

@app.route('/', methods=['GET', 'POST'])
def upload():
    if request.method == 'POST':
        customer = request.form.get('customer', '')
        machine = request.form.get('machine', '')
        description = request.form.get('description', '')

        # Load the template presentation
        prs = Presentation('failure ppt format.pptx')

        # Save and insert images into specific slides
        image_map = {
            'breaker': 2,
            'jobsite': 6,
            'working': 7,
            'inspection': 8
        }

        for field, slide_num in image_map.items():
            file = request.files.get(field)
            if file:
                filename = secure_filename(file.filename)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(filepath)
                slide = prs.slides[slide_num - 1]
                slide.shapes.add_picture(filepath, Inches(1), Inches(2), width=Inches(5))

        # Add text to slide 11
        slide11 = prs.slides[10]
        for shape in slide11.shapes:
            if shape.has_text_frame:
                shape.text_frame.text = f"Customer: {customer}\nMachine: {machine}\nDescription: {description}"
                break

        # Save the presentation to a BytesIO stream
        output = io.BytesIO()
        prs.save(output)
        output.seek(0)

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f'failure_report_{timestamp}.pptx'
        return send_file(output, as_attachment=True, download_name=filename)

    return render_template_string(HTML_FORM)

if __name__ == '__main__':
    app.run(debug=True)
