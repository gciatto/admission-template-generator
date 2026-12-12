edits:
    - remove language skills sheet (making it optional, via the yaml)
        * off by default in DTM, on in ISI
    - the instructions and contacts sheets should be merged, and only the following fields should be retained:
        * first name
        * surname
        * birth date
        * birth place
        * citizenship
    - in all sheets: remove the evidence filename and the page/section fields
    - in the degrees sheet:
        * remove institution country
        * remove programme student ID
        * remove main admission degree
        * remove credit system
        * merge credits and ECTS fields, retaining only:
            1. hours per credit
            2. programme credits -rename-> total credits in the programme
            3. credits acquired -rename-> total credits acquired by the candidate
        * merge final mark and GPA fields, retaining only 
            1. GPA -rename-> Cumulative Grade Point Average (GPA)
                * explain that this should be a number covering the entire programme, and averaging courses scores by their credit weight
                * explain that, if the programme does include a thesis discussion with a final mark – such as in the italian system – this should not be included, but rather the "base di laurea in 30esimi" should be reported as the CGPA
        * remove remaining exams: can be computed by the total credits - acquired credits
        * rename "degree cluster" to "degree type"
    - in the exams sheet:
        * rename original credits into credits
        * remove credits system
        * hours per credit should be inherited from the degree matching degree id
        * remove documented ects
        * merge grading type and scale direction into a single column named "grading system", with the following values:
            1. numeric "higher is better"
            2. numeric "lower is better"
            3. "pass/fail" 
            4. "letter grade"
            5. "attendance only"
            6. "other"
        * rename mark to grade
        * add ad hoc checks or warnings to the columns scale minimum/maximum and pass threshold, depending on the values of the grading system column, to ensure that the values are consistent with the grading system
        * add ad hoc check to grade column to ensure that the value is consistent with the grading system, and that it is within the scale minimum/maximum range
        * rename exam cluster to exam type
    - in the work experience sheet:
        * remove the following fields:
            1. paid? 
            2. schedule
    - in the language skills sheet:
        * remove the following fields:
            1. certificate id
            2. certificate expiry
        * rename test score into score
        * check that score scale contains a pair of values
    - in the internationalization sheet:
        * rename it to "Experiences abroad"
        * remove the following fields:
            1. relevant activity id
    - in the training and other activities sheet:
        * remove the following fields:
            1. relevant activity id
    - rename sheet degree class legend to [Legend] Degree types, remove sheet label color
    - rename sheet exam class legend to [Legend] Exam types, remove sheet label color