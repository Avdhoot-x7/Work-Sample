import os
import pandas as pd
import random
from openpyxl.styles import Alignment

# ========================= CONFIG =========================
CONTRIBUTOR_EMAIL = "avdhootchakradeo@gmail.com"
TOPIC_NUMBER = "040301"
VARIATION_NUMBER = 112
ASSIGN_NO = 3
YOUR_NAME = "Avadhut_Chakradeo"

# Output file
OUTPUT_FILENAME = f"Intern_{TOPIC_NUMBER}_{VARIATION_NUMBER}_{ASSIGN_NO}_Assign3_{YOUR_NAME}.xlsx"

# ===========================================================
columns = [
    "Sr. No", "Question Type", "Answer Type", "Topic Number", "Question (Text Only)",
    "Correct Answer 1", "Correct Answer 2", "Correct Answer 3", "Correct Answer 4",
    "Wrong Answer 1", "Wrong Answer 2", "Wrong Answer 3", "Time in seconds",
    "Difficulty Level", "Question (Image/ Audio/ Video)",
    "Contributor's Registered mailId", "Solution (Text Only)",
    "Solution (Image/ Audio/ Video)", "Variation Number"
]

# --- Data for the new question about angle measurement ---
CORRECT_ANSWER = ("degree, $^0$", "#अंश, $^0$")
WRONG_ANSWERS = [
    ("centimeter, cm", "#सेंटीमीटर, cm"),
    ("milliliter, ml", "#मिलिलिटर, ml"),
    ("gram, g", "#ग्राम, g"),
    (r"angle, $\angle$", r"#कोन, $\angle$"),
    ('inch, $^"$', '#इंच, $^"$'),
    ("foot, $'$", "#फूट, $'$"),
    (r"percent, $\%$", r"#टक्के, $\%$"),
]

rows = []

for i in range(1, 201):
    # Select 3 unique wrong answers
    wrong_options = random.sample(WRONG_ANSWERS, 3)

    # Question text
    question_formats = [
        "What is the name of the unit used for measurement of an angle and which symbol is used to show this?<br>#कोनाचे माप मोजण्यासाठी जे एकक वापरतात त्याचे नाव काय आणि ते कोणत्या चिन्हाद्वारे दाखवितात?<br>",
        "Which unit and symbol is used to measure and display the measurement of an angle?<br>#कोन मोजण्याच्या एककाचे नाव काय आहे आणि ते एकक दाखविण्यासाठीचे चिन्ह कोणते आहे?<br>"
    ]
    question_text = random.choice(question_formats)

    # Solution text
    solution_text = (
        "Ans : degree, $^o$.<br>"
        "Unit used for measurement of the angle is called as <b>degree</b> and"
        "<br>symbol used to show <b>degree</b> is, $^o$.<br>"
        "e.g. angle measuring $43$ degrees is represented as $43^o$.<br>"
        "Hence, <b>degree</b>, $^o$ is the answer.<br>#"
        "उत्तर : अंश, $^o$.<br>"
        "कोनाचे माप मोजण्यासाठी <b>अंश</b> या नावाचे एकक वापरतात आणि<br>"
        "<b>अंश</b> दाखविण्यासाठी $^o$ हे चिन्ह वापरतात.<br>"
        "उदा. $43$ अंश मापाचा कोन दाखविण्याची पद्धत $43^o$ अशी असते.<br>"
        "म्हणून, <b>अंश</b> , $^o$ हे उत्तर.<br>"
    )

    row = [None] * 19
    row[0] = i
    row[1] = "Text"
    row[2] = 1
    row[3] = TOPIC_NUMBER
    row[4] = question_text
    row[5] = f"{CORRECT_ANSWER[0]}<br>{CORRECT_ANSWER[1]}"+"<br>"
    row[9] = f"{wrong_options[0][0]}<br>{wrong_options[0][1]}"+"<br>"
    row[10] = f"{wrong_options[1][0]}<br>{wrong_options[1][1]}"+"<br>"
    row[11] = f"{wrong_options[2][0]}<br>{wrong_options[2][1]}<br>"+"<br>"
    row[12] = 60
    row[13] = 1 # Difficulty Level
    row[14] = "" # No image for this question
    row[15] = CONTRIBUTOR_EMAIL
    row[16] = solution_text
    row[18] = VARIATION_NUMBER

    rows.append(row)

rows.append(["****"])

# Save Excel
with pd.ExcelWriter(OUTPUT_FILENAME, engine='openpyxl') as writer:
    pd.DataFrame().to_excel(writer, sheet_name="Instruction", index=False)
    df = pd.DataFrame(rows, columns=columns)
    df.to_excel(writer, sheet_name="Questions", index=False)
    worksheet = writer.sheets["Questions"]
    for row in worksheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

print(f"✅ Excel file created: {OUTPUT_FILENAME}")