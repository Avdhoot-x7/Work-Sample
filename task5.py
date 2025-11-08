import random
import pandas as pd
import os
import re
from openpyxl.styles import Alignment

CONFIG = {
    "contributor_email": 'avdhootchakradeo@gmail.com',
    "topic_number": '0403030101',
    "variation_number": 108,
    "assign_no": 5,
    "your_name": 'AvdhootChakradeo',
    "total_questions": 200,
    "question_types": ['Text'],
    "answer_type": 1,
    "question_formats": [
        'In the figure shown for protractor, the centre of the protractor is shown by point  ____.<br>#',
        'दिलेल्या आकृतीमधे कोनमापकाचा केंद्रबिंदू  ____  या बिंदुने दाखविला आहे.<br>'
    ],
    "time_in_seconds": 60,
    "difficulty_level": 1,
    "append_marker": True,
}

IMAGE_DATA_BANK = [
    {
        "image_html": (
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_108_protractor1.png" '
            'style="width: 500px; height: auto; border: 1px solid #ccc;">'
            '</div>'
        ),
        "correct_option": '$C$.<br>',
        "wrong_options_pool": [
            '$A$.<br>', '$B$.<br>', '$D$.<br>', '$E$.<br>',
            '$F$.<br>', '$G$.<br>', '$H$.<br>'
        ],
        "solution_text": (
            'Ans : $C$.<br> A protractor is shown in the question figure.<br>The centre of the circle of which the protractor is a half part, is called the centre of the protractor.<br>'
            'In the figure this point is shown by point $C$.<br>'
            'Hence, centre of the protractor is $C$, is the answer.<br>#<br>'
            'उत्तर : $C$.<br>'
            'प्रश्नातील आकृतीत कोनमापक दाखविला आहे.<br> कोनमापक ज्या वर्तुळाचा अर्धभाग असतो, त्या वर्तुळाच्या केंद्राला कोनमापकाचा केंद्रबिंदू म्हणतात.<br>'
            'या आकृती मध्ये हा बिंदू म्हणजे $C$ बिंदू आहे.<br>'
            'म्हणून, येथे कोनमापकाचा केंद्रबिंदू $C$ आहे, हे उत्तर.<br>'
        )
    },
    {
        "image_html": (
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_108_protractor2.png" '
            'style="width: 500px; height: auto; border: 1px solid #ccc;">'
            '</div>'
        ),
        "correct_option": '$H$.<br>',
        "wrong_options_pool": [
            '$P$.<br>', '$Q$.<br>', '$R$.<br>', '$S$.<br>',
            '$U$.<br>', '$T$.<br>'
        ],
        "solution_text": (
            'Ans : $H$.<br> A protractor is shown in the question figure.<br>The centre of the circle of which the protractor is a half part, is called the centre of the protractor.<br>'
            'In the figure this point is shown by point $H$.<br>'
            'Hence, centre of the protractor is $H$, is the answer.<br>#<br>'
            'उत्तर : $H$.<br>'
            'प्रश्नातील आकृतीत कोनमापक दाखविला आहे.<br> कोनमापक ज्या वर्तुळाचा अर्धभाग असतो, त्या वर्तुळाच्या केंद्राला कोनमापकाचा केंद्रबिंदू म्हणतात.<br>'
            'या आकृती मध्ये हा बिंदू म्हणजे $H$ बिंदू आहे.<br>'
            'म्हणून, येथे कोनमापकाचा केंद्रबिंदू $H$ आहे, हे उत्तर.<br>'
        )
    },
    {
        "image_html": (
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_108_protractor3.png" '
            'style="width: 500px; height: auto; border: 1px solid #ccc;">'
            '</div>'
        ),
        "correct_option": '$R$.<br>',
        "wrong_options_pool": [
            '$L$.<br>', '$V$.<br>', '$W$.<br>', '$X$.<br>',
            '$Y$.<br>', '$Z$.<br>'
        ],
        "solution_text": (
            'Ans : $R$.<br> A protractor is shown in the question figure.<br>The centre of the circle of which the protractor is a half part, is called the centre of the protractor.<br>'
            'In the figure this point is shown by point $R$.<br>'
            'Hence, centre of the protractor is $R$, is the answer.<br>#<br>'
            'उत्तर : $R$.<br>'
            'प्रश्नातील आकृतीत कोनमापक दाखविला आहे.<br> कोनमापक ज्या वर्तुळाचा अर्धभाग असतो, त्या वर्तुळाच्या केंद्राला कोनमापकाचा केंद्रबिंदू म्हणतात.<br>'
            'या आकृती मध्ये हा बिंदू म्हणजे $R$ बिंदू आहे.<br>'
            'म्हणून, येथे कोनमापकाचा केंद्रबिंदू $R$ आहे, हे उत्तर.<br>'
        )
    },
    {
        "image_html": (
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_108_protractor4.png" '
            'style="width: 500px; height: auto; border: 1px solid #ccc;">'
            '</div>'
        ),
        "correct_option": '$P$.<br>',
        "wrong_options_pool": [
            '$J$.<br>', '$K$.<br>', '$L$.<br>', '$M$.<br>',
            '$N$.<br>', '$O$.<br>'
        ],
        "solution_text": (
            'Ans : $P$.<br> A protractor is shown in the question figure.<br>The centre of the circle of which the protractor is a half part, is called the centre of the protractor.<br>'
            'In the figure this point is shown by point $P$.<br>'
            'Hence, centre of the protractor is $P$, is the answer.<br>#<br>'
            'उत्तर : $P$.<br>'
            'प्रश्नातील आकृतीत कोनमापक दाखविला आहे.<br> कोनमापक ज्या वर्तुळाचा अर्धभाग असतो, त्या वर्तुळाच्या केंद्राला कोनमापकाचा केंद्रबिंदू म्हणतात.<br>'
            'या आकृती मध्ये हा बिंदू म्हणजे $P$ बिंदू आहे.<br>'
            'म्हणून, येथे कोनमापकाचा केंद्रबिंदू $P$ आहे, हे उत्तर.<br>'
        )
    }
]

COLUMNS = [
    'Sr. No',
    'Question Type',
    'Answer Type',
    'Topic Number',
    'Question (Text Only)',
    'Correct Answer 1',
    'Correct Answer 2',
    'Correct Answer 3',
    'Correct Answer 4',
    'Wrong Answer 1',
    'Wrong Answer 2',
    'Wrong Answer 3',
    'Time in seconds',
    'Difficulty Level',
    'Question (Image/ Audio/ Video)',
    'Contributor\'s Registered mailId',
    'Solution (Text Only)',
    'Solution (Image/ Audio/ Video)',
    'Variation Number'
]

def pick_question_type(types):
    if not types:
        return ""
    return random.choice(types)

def pick_question_text(formats):
    if not formats:
        return ""
    return random.choice(formats)

def pick_wrong_answers(pool, correct_answer, k=3):
    # Filter out the correct answer from the pool before sampling
    safe_pool = [opt for opt in pool if opt != correct_answer]
    if not pool:
        return ["" for _ in range(k)]
    if len(safe_pool) >= k:
        return random.sample(safe_pool, k)
    choices = pool.copy()
    while len(choices) < k:
        choices.append("")
    return choices[:k]

def build_rows(config):
    rows = []
    total = config.get("total_questions", 200)
    for i in range(1, total + 1):
        data_item = random.choice(IMAGE_DATA_BANK)

        correct_answer = data_item["correct_option"]
        image_html = data_item["image_html"]

        q_type = pick_question_type(config.get("question_types"))
        q_text = "".join(config.get("question_formats", []))
        wrongs = pick_wrong_answers(data_item["wrong_options_pool"], correct_answer.strip(), 3)
        
        # Dynamically create the solution text with the correct point
        #$P$.<br>
        point = correct_answer.replace('$', '').replace('.', '').replace('<br>', '').strip()

        solution_text = (
            f"Ans : ${point}$.<br>A protractor with different points marked on it, is shown in the given figure.<br>The centre of the circle of which the protractor is a half part, is called the centre of the protractor.<br>According to this description, the point ${point}$ is the centre of the protractor.<br>No other point shown, satisfies the given condition.<br>Hence, ${point}$, is the answer.<br>#"
            f"उत्तर : ${point}$.<br>दिलेल्या आकृतीत कोनमापक काही बिंदूंसह दाखविला आहे.<br>कोनमापक ज्या वर्तुळाचा अर्धभाग असतो, त्या वर्तुळाच्या केंद्राला कोनमापकाचा केंद्रबिंदू म्हणतात.<br>या वर्णना नुसार कोनमापकाचा केंद्र बिंदू ${point}$ आहे.<br>दिलेल्या पैकी इतर कोणताही बिंदू ही अट पळत नाही. <br>म्हणून, ${point}$, हे उत्तर.<br>"
        )

        row = [None] * len(COLUMNS)
        row[0] = i
        row[1] = q_type
        row[2] = config.get("answer_type", "")
        row[3] = config.get("topic_number", "")
        row[4] = q_text + image_html
        row[5] = correct_answer
        row[9] = wrongs[0] if wrongs else ""
        row[10] = wrongs[1] if len(wrongs) > 1 else ""
        row[11] = (wrongs[2] + "<br>") if len(wrongs) > 2 else ""
        row[12] = config.get("time_in_seconds", "")
        row[13] = config.get("difficulty_level", "")
        row[14] = '' # The image is now part of the question text in row[4]
        row[15] = config.get("contributor_email", "")
        row[16] = solution_text
        row[18] = config.get("variation_number", "")
        rows.append(row)
    if config.get("append_marker"):
        rows.append(["****"])
    return rows

def save_excel(rows, config):
    assign_no = config.get("assign_no", 1)
    topic_no = config.get("topic_number", "")
    var_no = config.get("variation_number", "")
    your_name = config.get("your_name", "")
    filename = f"Intern_{topic_no}_{var_no}_{assign_no}_Assign{assign_no}_{your_name}.xlsx"
    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="Instruction", index=False)
        df = pd.DataFrame(rows, columns=COLUMNS)
        df.to_excel(writer, sheet_name="Questions", index=False)
        worksheet = writer.sheets["Questions"]
        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    print(f"✅ Excel file created: {filename}")

def main():
    rows = build_rows(CONFIG)
    save_excel(rows, CONFIG)

if __name__ == "__main__":
    main()