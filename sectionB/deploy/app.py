
from flask import Flask, request, jsonify, render_template
import joblib
import pandas as pd
import numpy as np

app = Flask(__name__)
model = joblib.load("covid_model.pkl")

num_cols = ['Other complications', 'Age']
cat_cols = ['Sex', 'Chest pain', 'Chills or sweats', 'Confused or disoriented', 'Cough', 'Diarrhea', 'Difficulty breathing or Dyspnea', 'Digested blood or coffee grounds in vomit', 'Pain behind eyes or Sensitivity to light', 'Bleeding from the eyes', 'Fatigue or general weakness', 'Fever', 'Fluid in the lung cavity', 'Fluid in lung cavity in auscultation', 'Fluid in cavity through X-Ray', 'Bleeding of the gums', 'Headache', 'Joint pain or arthritis', 'Thorax (sore throat)', 'Malaise', 'Muscle pain', 'Nausea', 'Other clinical symptoms', 'Pharyngeal exudate', 'Rapid breathing', 'Runny nose', 'Maculopapular rash', 'Sore throat or pharyngitis', 'Bleeding or bruising', 'Vomiting', 'Abnormal lung X-Ray findings', 'Conjunctivitis', 'Acute respiratory distress syndrome', 'Pneumonia (clinical or radiologic)', 'Loss of Taste', 'Loss of Smell', 'Cough with sputum', 'Cough with heamoptysis', 'Enlarged lymph nodes', 'Wheezing', 'Skin ulcers', 'Inability to walk', 'Indrawing of chest wall']
all_cols = num_cols + cat_cols

@app.route("/", methods=["GET"])
def home():
    return render_template("index.html")

@app.route("/predict", methods=["POST"])
def predict():
    data = request.form.to_dict()
    row = {}
    for col in all_cols:
        val = data.get(col)
        if col in num_cols:
            try:
                row[col] = float(val) if val not in [None, ""] else np.nan
            except:
                row[col] = np.nan
        else:
            row[col] = str(val).upper() if val not in [None, ""] else "UNKNOWN"
    X = pd.DataFrame([row])
    proba = model.predict_proba(X)[:,1][0]
    pred = int(proba >= 0.5)
    return jsonify({"probability": float(proba), "prediction": pred})

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000, debug=True)
