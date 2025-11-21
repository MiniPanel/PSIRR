1. Place your Excel template in the project folder and name it exactly: `PSIR template.xlsx` (or change TEMPLATE_PATH in server.py).


2. Create a virtual environment (recommended) and install requirements:


python -m venv .venv
source .venv/bin/activate # Linux/macOS
.venv\Scripts\activate # Windows
pip install -r requirements.txt


3. Run the Flask server:


python server.py


4. Open the form in your browser:


http://127.0.0.1:5000


5. Fill the fields and submit. After submission, the download link will appear. Click "Download Updated Excel" to save the updated file.


6. Output file is written to `output/updated_escalation.xlsx`.