# This is a sample Python script.
import datetime
import sys
# Press Shift+F10 to execute it or replace it with your code.
# Press Double Shift to search everywhere for classes, files, tool windows, actions, and settings.


from multiprocessing import Pool
import csv
from docx import Document
import os
from pathlib import Path
from docx.shared import Pt

from docx.text.paragraph import Paragraph
from docxcompose.composer import Composer
from docx.oxml.ns import qn
from docx2pdf import convert
import time


TemplateRecognition = ".\STEM_Pathways\STEM Pathways Ceremony Certificate - RecognitionTemplate.docx"
TemplateAchievement = ".\STEM_Pathways\STEM Pathways Ceremony Certificate - AchievementTemplate.docx"
SpreadSheet         = ".\STEM_Pathways\Processed_Induction_Ceremony_v3 - AIO.csv"
# real sheets - for comsci and engineering

# TemplateRecognition = ".\STEM_Pathways\STEM Pathways Ceremony Certificate - RecognitionTemplate-MATH.docx"
# TemplateAchievement = ".\STEM_Pathways\STEM Pathways Ceremony Certificate - AchievementTemplate-MATHs.docx"
# SpreadSheet         = ".\STEM_Pathways\Processed_Induction_Ceremony_v4-MATH.csv"
#real sheets - math



#if you're doing a folder, the relative paths require .\ and the rest of the paths can be copied with "Ctrl + Shift + C".
# be sure to remove the quotation marks before putting it in.

monthDict = {
    1 : "January",  2 : "February",     3 : "March",
    4 : "April",    5 : "May",          6 : "June",
    7 : "July",     8 : "August",       9 : "September",
    10 : "October", 11 :"November",     12 : "December"
}

year        = datetime.datetime.now().year
month       = datetime.datetime.now().month
monthWord   = monthDict.get(month)
day         = datetime.datetime.now().day


studentcount                = 0
InductionCount              = 0
AchievementCount            = 0


needInfo = False

def statcounter():
    global studentcount
    global InductionCount
    global AchievementCount

    with open(SpreadSheet, encoding='utf-8-sig') as csvfile:
        reader = csv.DictReader(csvfile)
        for row in reader:
            Certificate = row['Certificate']
            studentcount += 1
            if (Certificate == "Induction"):
                InductionCount += 1
            elif (Certificate == "Achievement"):
                AchievementCount += 1

def all_paragraphs(doc):
    for p in doc.element.body.iter(qn('w:p')):
        yield Paragraph(p, doc)
    # gives all the paragraphs within a doc, pausing and sending after every one

def num2suffix(day):
    if      ( day == 12 ):
        return "th"
    elif    ( (day % 10 ) == 1 ):
        return "st"
    elif    ( (day % 10 ) == 2 ):
        return "nd"
    elif    ( (day % 10 ) == 3):
        return "rd"
    elif    ( day == -1 ):
        raise ValueError(f"Unknown certificate type: {day}")
    else:   # or (int(month) == 5) or (int(month) == 6) #tbh works with everything else
        return "th"

def replace_in_paragraph(paragraph, old, new, font_name, size, bold, superscript):
    while True:
        runs = paragraph.runs
        full = "".join(r.text for r in runs)
        start = full.find(old)
        if start == -1:
            return
        end = start + len(old)

        pos = 0
        placed = False
        for run in runs:
            run_start, run_end = pos, pos + len(run.text)
            pos = run_end
            if run_end <= start or run_start >= end:
                continue

            s = max(start, run_start) - run_start
            e = min(end, run_end) - run_start
            if not placed:
                run.text = run.text[:s] + new + run.text[e:]
                run.font.name = font_name
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.superscript = superscript  # new line
                placed = True
            else:
                run.text = run.text[:s] + run.text[e:]
# paragraphs are made of runs
# a run is continuous piece of text with the same format
#  use the full text to find the start. the end is end of old
#  for every run its start and end is 0 and end of the run's text.
# replace that bulk, then mark it as true.
# now the run = rest of the start - bulk - rest of the end


def fileCheck():
    print(os.getcwd())

    if ( not(os.path.exists(SpreadSheet)) or not(SpreadSheet.endswith('.csv')) ):
        print("Spreadsheet filepath is invalid.")

    Templates = [TemplateRecognition, TemplateAchievement]
    for template in Templates:
        if ( not(os.path.exists(template)) or not(template.endswith('.docx')) ):
            print(f"Template filepath is invalid: {template}")

    #check if they exist and they're the correct file format. if it's messy, it's because it's easier for me to read

def readsheetmerge(sheet, Month, Years, Day):
    docs = []
    with open(sheet, encoding='utf-8-sig') as csvfile:
        reader = csv.DictReader(csvfile)
        for row in reader:
            SFN = row['Full Name']
            Certificate = row['Certificate']
            print(SFN + " - " + Certificate)
            student_doc = assignMerge(SFN, Certificate, Month, Years, Day)
            docs.append(student_doc)
    return docs
    #reads the sheet for names. read readsheetmerge() for the rest of the comments
    # return

def assignMerge(StudentFullName, Certificate, Month, Year, Day):
    # string, string, string, string, string
    Template = None
    if  ( (Certificate == "Recognition") or (Certificate == "Induction") ):
        Template = TemplateRecognition
    elif (Certificate == "Achievement"):
        Template = TemplateAchievement
    else:
        return -1
        #if you got a -1 it should throw an ERROR.

    doc = Document(Template)

    Suffix      = num2suffix(Day)
    Day         = str(Day)

    # toReplace             Replacement, Font, Size, Boldness, Superscript
    replacements = {
        "{{FULLNAME}}":     (StudentFullName,       "Monotype Corsiva", 36, True, False),
        "{{DAY}}":          (Day,                   "Monotype Corsiva", 16, False, False),
        "{{DAYSUFFIX}}":    (Suffix,                "Monotype Corsiva", 16, False, True),
        "{{MONTH}}":        (Month,                 "Monotype Corsiva", 16, False, False),
        "{{YEAR}}":         (Year,                  "Monotype Corsiva", 16, False, False),
    }

    for paragraph in all_paragraphs(doc):
        for old_text, (new_text, font_name, size, bold, superscript) in replacements.items():
            replace_in_paragraph(paragraph, old_text, new_text, font_name, size, bold, superscript)
    return doc
    # returns the newly created document, read assign() for the rest of the comments

def createCertificates(spreadsheet, month, year, day):
    #filepath string string string
    all_docs = readsheetmerge(spreadsheet, monthWord, year, day)
    #this will correctly

    if all_docs:
        master = Composer(all_docs[0])
        for doc in all_docs[1:]:
            master.doc.add_page_break()  # ensure each student starts on a new page
            master.append(doc)

        output_folder = Path("output")
        output_folder.mkdir(parents=True, exist_ok=True)

        filename = (f"{year}-{month:02d}-{day:02d}-STEMPathwaysCertificates")
        # Year-Month-Day-STEMPathwaysCertificates

        # filename = (f"{year}-{month:02d}-{day:02d}-STEMPathwaysCertificates-MATH")
        # Year-Month-Day-STEMPathwaysCertificates-MATH

        master.save(output_folder / (filename + ".docx"))
        convert((output_folder / (filename + ".docx")), (output_folder / (filename + ".pdf")))
    # until it's done reading all_docs
    # there's a list of docs called masterdocs using composer - (from docxcompose)
    # this doc skips to the 2nd student, adds a page break, then appends the doc.
    # the rest is naming, saving, and converting the file.
    # merged version

    print("Certificates printed from: " + SpreadSheet + " are complete. They are stored in the output folder.")

if __name__ == '__main__':
    # year = 2026
    # month = 10
    # day = 22
    # YearOfGraduation = 2030
    #manually inputted year and month

    Years = str(year)

    # print(Years)
    # print(monthCorrected)

    fileCheck()

    createCertificates(SpreadSheet, month, Years, day)
    if needInfo:
        statcounter()
        print(f"Number of Students: {studentcount}")
        print(f"Number of Inductions: {InductionCount}")
        print(f"Number of Achievements: {AchievementCount}")

# See PyCharm help at https://www.jetbrains.com/help/pycharm/
