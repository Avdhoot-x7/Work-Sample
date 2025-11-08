import pandas as pd
import random
from openpyxl.styles import Alignment

# ========================= CONFIG =========================
CONTRIBUTOR_EMAIL = "avdhootchakradeo@gmail.com"
TOPIC_NUMBER = "0403030101"
VARIATION_NUMBER = 107
ASSIGN_NO = 4
YOUR_NAME = "Avdhoot_Chakradeo"



# Output file
OUTPUT_FILENAME = f"Intern_{TOPIC_NUMBER}_{VARIATION_NUMBER}_{ASSIGN_NO}_Assign4_{YOUR_NAME}.xlsx"

# ===========================================================
columns = [
    "Sr. No", "Question Type", "Answer Type", "Topic Number", "Question (Text Only)",
    "Correct Answer 1", "Correct Answer 2", "Correct Answer 3", "Correct Answer 4",
    "Wrong Answer 1", "Wrong Answer 2", "Wrong Answer 3", "Time in seconds",
    "Difficulty Level", "Question (Image/ Audio/ Video)",
    "Contributor's Registered mailId", "Solution (Text Only)",
    "Solution (Image/ Audio/ Video)", "Variation Number"
]

FIGURES = [
    '<div style="display: flex; justify-content: center; align-items: center; width: 100%; height: auto;"><div style="width:300px; height:200px; overflow:hidden; border:1px solid &num;ccc;"><img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_103_protactor.png" style="transform: scale(2.9) translate(-70%,-17%);transform-origin: center left;width:100%; height:auto;"></div></div>',
    '<div style="display: flex; justify-content: center; align-items: center; width: 100%; height: auto;"><div style="width:300px; height:200px; overflow:hidden; border:1px solid &num;ccc;"><img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_103_protactor.png" style="transform: scale(2.9) translate(5%,-17%); transform-origin: center left; width:100%; height:auto;"></div></div>'
]

# ==========================================================================

def generate_questions(total_questions=200):
    """Generates a specified number of question rows."""
    rows = []

    # --- Data for the question ---
    CORRECT_ANSWER = "$1^0$.<br>#<b>१°</b>.<br>"
    WRONG_ANSWERS_POOL = [
    "$10^0$.<br>#<b>१०°</b>.<br>",
    "$90^0$.<br>#<b>९०°</b>.<br>",
    "$0^0$.<br>#<b>०°</b>.<br>",
    "$180^0$.<br>#<b>१८०°</b>.<br>",
    "$9^0$.<br>#<b>९°</b>.<br>"
]


    for i in range(1, total_questions + 1):
        figure = FIGURES[(i - 1) % len(FIGURES)]

        wrong_answers = random.sample(WRONG_ANSWERS_POOL, 3)

        # Question text
        question_formats = [
            "What is the minimum value of angle that can be measured using a protractor?<br>#कोनामापकाच्या साहाय्याने कमीत कमी किती अंशाचा कोन मोजता येतो?",
            "What is the smallest measurable angle using protractor?<br>#कोनमापकाच्या साहाय्याने मोजू शकू अशा लहानात लहान कोनाचे माप किती असते?"
        ]
        question_text = random.choice(question_formats) + "<br>"

        # Solution text
        solution_text = (
            "Ans : $1^o$.<br>"
            "The Protractor is as shown in the image below.<br>"
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_103_protactor.png" '
            'style="width: 300px; height: auto; border: 1px solid &num;ccc;">'
            '</div>'
            "From the image we can see that, along the curved edge various marks of different lengths are shown with certain fixed interval.<br>"
            "Larger lines are marked as $10^o, 20^o, . . . $.<br>"
            "If we count the number of divisions between any two consecutive longest marks say, $10^o$ to $20^o$, we get $10$ such divisions.<br>"
            "(see the figure given below)<br>"
            f"{figure}"
            "Hence, for a difference of $10^o$ there are $10$ divisions.<br>"
            "So, each division corresponds to $1^o$.<br>"
            "Since, there are no further divisions, the smallest measurement is $1^o$ for $1$ division.<br>"
            "Hence, $1^o$ is the answer.<br>#"
            "उत्तर : $1^o$.<br>"
            "खालील आकृती मध्ये कोनमापक दाखविला आहे.<br>"
            '<div style="text-align: center;">'
            '<img src="https://portal.coepvlab.ac.in/VirtualMathsLab/media/0403030101_103_protactor.png" '
            'style="width: 300px; height: auto; border: 1px solid &num;ccc;">'
            '</div>'
            "या चित्रामधून आपल्याला असे दिसते की, याच्या वक्राकार कडेवर ठराविक अंतरावर वेगवेगळ्या लांबीच्या खुणा आहेत.<br>"
            "सर्वात जास्त लांबीच्या खुणांवर $10^o, 20^o, . . . $ असे आकडे लिहिले आहेत.<br>"
            "जर यातील सर्वात जास्त लांबीच्या दोन सलग खुणांमधील (समजा $10^o$ ते $20^o$) भाग मोजले तर ते $10$ भाग आहेत असे समजते.<br>"
            f"{figure}"
            "म्हणजेच $10^o$ च्या फरकात $10$ खुणा दिसतात.<br>"
            "याचाच अर्थ प्रत्येक भाग $1^o$ चा आहे.<br>"
            "या भागांपेक्षा लहान भाग नाहीत, म्हणून एका सर्वात लहान भागाचे माप $1^o$ आहे, असे म्हणता येते.<br>"
            "म्हणून, $1^o$ हे उत्तर.<br>"
        )


        row = [None] * 19
        row[0] = i
        row[1] = "Text"
        row[2] = 1
        row[3] = TOPIC_NUMBER
        row[4] = question_text
        row[5] = CORRECT_ANSWER
        row[9] = wrong_answers[0]
        row[10] = wrong_answers[1]
        row[11] = wrong_answers[2]+"<br>"
        row[12] = 60
        row[13] = 1
        row[15] = CONTRIBUTOR_EMAIL
        row[16] = solution_text
        row[18] = VARIATION_NUMBER

        rows.append(row)

    rows.append(["****"])
    return rows

def save_to_excel(rows):
    """Saves the generated rows to an Excel file."""
    with pd.ExcelWriter(OUTPUT_FILENAME, engine='openpyxl') as writer:
        pd.DataFrame().to_excel(writer, sheet_name="Instruction", index=False)
        df = pd.DataFrame(rows, columns=columns)
        df.to_excel(writer, sheet_name="Questions", index=False)
        worksheet = writer.sheets["Questions"]
        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

    print(f"✅ Excel file created: {OUTPUT_FILENAME}")

if __name__ == "__main__":
    question_rows = generate_questions(total_questions=200)
    save_to_excel(question_rows)
