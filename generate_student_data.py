import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

def Unicode_to_KrutiDev(unicode_substring):
    modified_substring = unicode_substring

    array_one = ["‘",   "’",   "“",   "”",   "(",    ")",   "{",    "}",   "=", "।",  "?",  "-",  "µ", "॰", ",", ".", "् ", 
    "०",  "१",  "२",  "३",     "४",   "५",  "६",   "७",   "८",   "९", "x", 

    "फ़्",  "क़",  "ख़",  "ग़", "ज़्", "ज़",  "ड़",  "ढ़",   "फ़",  "य़",  "ऱ",  "ऩ",  
    "त्त्",   "त्त",     "क्त",  "दृ",  "कृ",

    "ह्न",  "ह्य",  "हृ",  "ह्म",  "ह्र",  "ह्",   "द्द",  "क्ष्", "क्ष", "त्र्", "त्र","ज्ञ",
    "छ्य",  "ट्य",  "ठ्य",  "ड्य",  "ढ्य", "द्य","द्व",
    "श्र",  "ट्र",    "ड्र",    "ढ्र",    "छ्र",   "क्र",  "फ्र",  "द्र",   "प्र",   "ग्र", "रु",  "रू",
    "्र",

    "ओ",  "औ",  "आ",   "अ",   "ई",   "इ",  "उ",   "ऊ",  "ऐ",  "ए", "ऋ",

    "क्",  "क",  "क्क",  "ख्",   "ख",    "ग्",   "ग",  "घ्",  "घ",    "ङ",
    "चै",   "च्",   "च",   "छ",  "ज्", "ज",   "झ्",  "झ",   "ञ",

    "ट्ट",   "ट्ठ",   "ट",   "ठ",   "ड्ड",   "ड्ढ",  "ड",   "ढ",  "ण्", "ण",  
    "त्",  "त",  "थ्", "थ",  "द्ध",  "द", "ध्", "ध",  "न्",  "न",  

    "प्",  "प",  "फ्", "फ",  "ब्",  "ब", "भ्",  "भ",  "म्",  "म",
    "य्",  "य",  "र",  "ल्", "ल",  "ळ",  "व्",  "व", 
    "श्", "श",  "ष्", "ष",  "स्",   "स",   "ह",     

    "ऑ",   "ॉ",  "ो",   "ौ",   "ा",   "ी",   "ु",   "ू",   "ृ",   "े",   "ै",
    "ं",   "ँ",   "ः",   "ॅ",    "ऽ",  "् ", "्" ]

    array_two = ["^", "*",  "Þ", "ß", "¼", "½", "¿", "À", "¾", "A", "\\", "&", "&", "Œ", "]", "-", "~ ", 
    "å",  "ƒ",  "„",   "…",   "†",   "‡",   "ˆ",   "‰",   "Š",   "‹", "Û",

    "¶",   "d",    "[k",  "x",  "T",  "t",   "M+", "<+", "Q",  ";",    "j",   "u",
    "Ù",   "Ùk",   "Dr",    "–",   "—",       

    "à",   "á",    "â",   "ã",   "ºz",  "º",   "í", "{", "{k",  "«", "=", "K", 
    "Nî",   "Vî",    "Bî",   "Mî",   "<î", "|", "}",
    "J",   "Vª",   "Mª",  "<ªª",  "Nª",   "Ø",  "Ý",   "æ", "ç", "xz", "#", ":",
    "z",

    "vks",  "vkS",  "vk",    "v",   "bZ",  "b",  "m",  "Å",  ",s",  ",",   "_",

    "D",  "d",    "ô",     "[",     "[k",    "X",   "x",  "?",    "?k",   "³", 
    "pkS",  "P",    "p",  "N",   "T",    "t",   "÷",  ">",   "¥",

    "ê",      "ë",      "V",  "B",   "ì",       "ï",     "M",  "<",  ".", ".k",   
    "R",  "r",   "F", "Fk",  ")",    "n", "/",  "/k",  "U", "u",   

    "I",  "i",   "¶", "Q",   "C",  "c",  "H",  "Hk", "E",   "e",
    "¸",   ";",    "j",  "Y",   "y",  "G",  "O",  "o",
    "'", "'k",  "\"", "\"k", "L",   "l",   "g",      

    "v‚",    "‚",    "ks",   "kS",   "k",     "h",    "q",   "w",   "`",    "s",    "S",
    "a",    "¡",    "%",     "W",   "·",   "~ ", "~"]

    array_one_length = len(array_one)

    # Specialty characters
    modified_substring = modified_substring.replace("क़", "क़")   
    modified_substring = modified_substring.replace("ख़‌", "ख़")
    modified_substring = modified_substring.replace("ग़", "ग़")
    modified_substring = modified_substring.replace("ज़", "ज़")
    modified_substring = modified_substring.replace("ड़", "ड़")
    modified_substring = modified_substring.replace("ढ़", "ढ़")
    modified_substring = modified_substring.replace("ऩ", "ऩ")
    modified_substring = modified_substring.replace("फ़", "फ़")
    modified_substring = modified_substring.replace("य़", "य़")
    modified_substring = modified_substring.replace("ऱ", "ऱ")
    modified_substring = modified_substring.replace("ि", "f")

    # Replace Unicode with ASCII
    for input_symbol_idx in range(0, array_one_length):
        modified_substring = modified_substring.replace(array_one[input_symbol_idx], array_two[input_symbol_idx])

    # Move "f" to correct position
    modified_substring = "  " + modified_substring + "  "
    position_of_f = modified_substring.find("f")
    while (position_of_f != -1):
        modified_substring = modified_substring[:position_of_f-1] + modified_substring[position_of_f] + modified_substring[position_of_f-1] + modified_substring[position_of_f+1:]
        position_of_f = modified_substring.find("f", position_of_f + 1)
    modified_substring = modified_substring.strip()

    # Move "half R" to correct position and replace
    modified_substring = "  " + modified_substring + "  "
    position_of_r = modified_substring.find("j~")
    set_of_matras = ["‚", "ks", "kS", "k", "h", "q", "w", "`", "s", "S", "a", "¡", "%", "W", "·", "~ ", "~"]
    while (position_of_r != -1):    
        modified_substring = modified_substring.replace("j~", "", 1)
        if modified_substring[position_of_r + 1] in set_of_matras:
            modified_substring = modified_substring[:position_of_r + 2] + "Z" + modified_substring[position_of_r + 2:]
        else:
            modified_substring = modified_substring[:position_of_r + 1] + "Z" + modified_substring[position_of_r + 1:]
        position_of_r = modified_substring.find("j~")
    modified_substring = modified_substring.strip()

    return modified_substring

# Transcribed Data
data = [
    # Image 1
    {"student_name": "सानिया पात्रे", "father_name": "दिलहरण पात्रे", "mother_name": "शशि बाई", "relation": "की", "dob_digits": "05/12/2012", "dob_words": "पाँच दिसम्बर दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 727, "adm_date": "26/06/23"},
    {"student_name": "संजीवनी धीरज", "father_name": "दसराम धीरज", "mother_name": "शिव कुमारी", "relation": "की", "dob_digits": "22/07/2012", "dob_words": "बाईस जुलाई दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 748, "adm_date": "30/06/23"},
    {"student_name": "शालिनी साहू", "father_name": "सुनील कुमार साहू", "mother_name": "रंजीता साहू", "relation": "की", "dob_digits": "14/11/2011", "dob_words": "चौदह नवम्बर दो हजार ग्यारह", "caste": "साहू", "category": "अपिव", "adm_no": 749, "adm_date": "30/06/23"},
    {"student_name": "श्रेया खोबरागड़े", "father_name": "मनीराम खोबरागड़े", "mother_name": "रजनी बाई", "relation": "की", "dob_digits": "12/12/2012", "dob_words": "बारह दिसम्बर दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 733, "adm_date": "26/06/23"},
    {"student_name": "सुमित लहरे", "father_name": "कामता प्रसाद लहरे", "mother_name": "इंदिरा बाई", "relation": "का", "dob_digits": "13/12/2012", "dob_words": "तेरह दिसम्बर दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 739, "adm_date": "27/06/23"},
    # Image 2
    {"student_name": "कुलेश्वर कुमार भारद्वाज", "father_name": "शिवप्रसाद", "mother_name": "सम्मत बाई", "relation": "का", "dob_digits": "07/02/2012", "dob_words": "सात फरवरी दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 755, "adm_date": "12/07/23"},
    {"student_name": "करन रात्रे", "father_name": "महाजन रात्रे", "mother_name": "सीता बाई", "relation": "का", "dob_digits": "21/07/2011", "dob_words": "इक्कीस जुलाई दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 741, "adm_date": "27/06/23"},
    {"student_name": "कोहिनूर पात्रे", "father_name": "राजू पात्रे", "mother_name": "रामकली पात्रे", "relation": "का", "dob_digits": "13/01/2012", "dob_words": "तेरह जनवरी दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 750, "adm_date": "05/07/23"},
    {"student_name": "लक्की यादव", "father_name": "संजय यादव", "mother_name": "उर्मिला बाई", "relation": "का", "dob_digits": "27/02/2012", "dob_words": "सत्ताइस फरवरी दो हजार बारह", "caste": "यादव", "category": "अपिव", "adm_no": 734, "adm_date": "27/06/23"},
    {"student_name": "माधुरी चंद्राकर", "father_name": "दिलीप कुमार", "mother_name": "सुकवारा बाई", "relation": "की", "dob_digits": "01/01/2012", "dob_words": "एक जनवरी दो हजार बारह", "caste": "कुर्मी", "category": "अपिव", "adm_no": 735, "adm_date": "27/06/23"},
    {"student_name": "मानसी चौहान", "father_name": "सुखराम चौहान", "mother_name": "करुणा चौहान", "relation": "की", "dob_digits": "15/10/2012", "dob_words": "पंद्रह अक्टूबर दो हजार बारह", "caste": "चौहान", "category": "सामान्य", "adm_no": 736, "adm_date": "27/06/23"},
    {"student_name": "निकिता", "father_name": "रमेश चंद्राकर", "mother_name": "आशा बाई", "relation": "की", "dob_digits": "26/06/2012", "dob_words": "छब्बीस जून दो हजार बारह", "caste": "कुर्मी", "category": "अपिव", "adm_no": 738, "adm_date": "27/06/23"},
    {"student_name": "प्रीति यादव", "father_name": "टीकाराम यादव", "mother_name": "लीला बाई", "relation": "की", "dob_digits": "01/01/2010", "dob_words": "एक जनवरी दो हजार दस", "caste": "यादव", "category": "अपिव", "adm_no": 751, "adm_date": "05/07/23"},
    {"student_name": "राजकुमार लहरे", "father_name": "राजकुमार लहरे", "mother_name": "नीतू", "relation": "का", "dob_digits": "02/06/2011", "dob_words": "दो जून दो हजार ग्यारह", "caste": "सतनामी", "category": "अजा", "adm_no": 754, "adm_date": "08/07/23"},
    {"student_name": "रेणुका चंद्राकर", "father_name": "धनंजय चंद्राकर", "mother_name": "लछु बाई", "relation": "की", "dob_digits": "13/02/2013", "dob_words": "तेरह फरवरी दो हजार तेरह", "caste": "कुर्मी", "category": "अपिव", "adm_no": 746, "adm_date": "28/06/23"},
    {"student_name": "रिया चौहान", "father_name": "देवनाथ चौहान", "mother_name": "सरिता चौहान", "relation": "की", "dob_digits": "02/04/2011", "dob_words": "दो अप्रैल दो हजार ग्यारह", "caste": "चौहान", "category": "सामान्य", "adm_no": 743, "adm_date": "28/06/23"},
    {"student_name": "साधना चंद्राकर", "father_name": "मुकेश चंद्राकर", "mother_name": "प्रीति चंद्राकर", "relation": "की", "dob_digits": "12/05/2013", "dob_words": "बारह मई दो हजार तेरह", "caste": "कुर्मी", "category": "अपिव", "adm_no": 747, "adm_date": "28/06/23"},
    {"student_name": "समीर कुमार", "father_name": "कामता प्रसाद", "mother_name": "सगनी बाई", "relation": "का", "dob_digits": "13/04/2012", "dob_words": "तेरह अप्रैल दो हजार बारह", "caste": "गोंड़", "category": "अजजा", "adm_no": 737, "adm_date": "27/06/23"},
    {"student_name": "समीर मरकाम", "father_name": "विष्णु मरकाम", "mother_name": "रानी बाई", "relation": "का", "dob_digits": "20/05/2012", "dob_words": "बीस मई दो हजार बारह", "caste": "गोंड़", "category": "अजजा", "adm_no": 729, "adm_date": "26/06/23"},
    # Image 3
    {"student_name": "आँचल चौहान", "father_name": "भरत चौहान", "mother_name": "रानी बाई", "relation": "की", "dob_digits": "20/09/2012", "dob_words": "बीस सितम्बर दो हजार बारह", "caste": "चौहान", "category": "सामान्य", "adm_no": 732, "adm_date": "26/06/23"},
    {"student_name": "अमन कुमार सिदार", "father_name": "कांता प्रसाद सिदार", "mother_name": "बैजंत्री बाई", "relation": "का", "dob_digits": "01/06/2011", "dob_words": "एक जून सन् दो हजार ग्यारह", "caste": "गोंड़", "category": "अजजा", "adm_no": 756, "adm_date": "12/07/23"},
    {"student_name": "अनामिका", "father_name": "निरंजन सिदार", "mother_name": "उषा बाई", "relation": "की", "dob_digits": "25/06/2012", "dob_words": "पच्चीस जून दो हजार बारह", "caste": "गोंड़", "category": "अजजा", "adm_no": 730, "adm_date": "26/06/23"},
    {"student_name": "आनंद कुमार", "father_name": "संतोष कुमार", "mother_name": "राजेश्वरी", "relation": "का", "dob_digits": "13/12/2012", "dob_words": "तेरह दिसम्बर दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 728, "adm_date": "26/06/23"},
    {"student_name": "अनिकेत कुमार सिदार", "father_name": "मनोज कुमार सिदार", "mother_name": "सावित्री बाई", "relation": "का", "dob_digits": "13/08/2012", "dob_words": "तेरह अगस्त दो हजार बारह", "caste": "गोंड़", "category": "अजजा", "adm_no": 731, "adm_date": "26/06/23"},
    {"student_name": "अंजली कुमारी पटेल", "father_name": "गजानंद बाबू पटेल", "mother_name": "पूर्णिमा पटेल", "relation": "की", "dob_digits": "28/06/2012", "dob_words": "अट्ठाइस जून दो हजार बारह", "caste": "मरार", "category": "अपिव", "adm_no": 744, "adm_date": "28/06/23"},
    {"student_name": "अंशु", "father_name": "अमृत", "mother_name": "संतबाई", "relation": "की", "dob_digits": "09/10/2012", "dob_words": "नौ अक्टूबर दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 752, "adm_date": "05/07/23"},
    {"student_name": "अंशु चंद्राकर", "father_name": "नरेश चंद्राकर", "mother_name": "लक्ष्मी बाई", "relation": "की", "dob_digits": "08/12/2012", "dob_words": "आठ दिसम्बर दो हजार बारह", "caste": "कुर्मी", "category": "अपिव", "adm_no": 745, "adm_date": "28/06/23"},
    {"student_name": "अर्जुन", "father_name": "महाजन रात्रे", "mother_name": "सीता बाई", "relation": "का", "dob_digits": "10/07/2012", "dob_words": "दस जुलाई दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 742, "adm_date": "27/06/23"},
    {"student_name": "गोपाला", "father_name": "संजय यादव", "mother_name": "सतरूपा", "relation": "का", "dob_digits": "11/03/2011", "dob_words": "ग्यारह मार्च दो हजार ग्यारह", "caste": "यादव", "category": "अपिव", "adm_no": 757, "adm_date": "20/07/23"},
    {"student_name": "ईशान बघेल", "father_name": "अमृत बघेल", "mother_name": "अमृता बघेल", "relation": "का", "dob_digits": "17/06/2012", "dob_words": "सत्रह जून दो हजार बारह", "caste": "सतनामी", "category": "अजा", "adm_no": 740, "adm_date": "27/06/23"}
]

def main():
    excel_path = 'c:\\Users\\Administrator\\Desktop\\school\\extracted_data.xlsx'
    
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Extracted Data"
        
        # Headers
        headers = ["Student Name", "Father Name", "Mother Name", "Relation", "DOB (Digits)", "DOB (Words)", "Caste", "Category", "Adm No", "Adm Date"]
        ws.append(headers)
        
        krutidev_font = Font(name='Kruti Dev 010', size=12)
        
        for entry in data:
            row = []
            # Prepare row data, applying font conversion where needed
            # We will write values first, then apply font
            
            # 1. Student Name (Hindi)
            row.append(Unicode_to_KrutiDev(entry['student_name']))
            # 2. Father Name (Hindi)
            row.append(Unicode_to_KrutiDev(entry['father_name']))
            # 3. Mother Name (Hindi)
            row.append(Unicode_to_KrutiDev(entry['mother_name']))
            # 4. Relation (Hindi)
            row.append(Unicode_to_KrutiDev(entry['relation']))
            # 5. DOB Digits
            row.append(entry['dob_digits'])
            # 6. DOB Words (Hindi)
            row.append(Unicode_to_KrutiDev(entry['dob_words']))
            # 7. Caste (Hindi)
            row.append(Unicode_to_KrutiDev(entry['caste']))
            # 8. Category (Hindi)
            row.append(Unicode_to_KrutiDev(entry['category']))
            # 9. Adm No
            row.append(entry['adm_no'])
            # 10. Adm Date
            row.append(entry['adm_date'])
            
            ws.append(row)
            
            # Apply font to the current row (which is ws.max_row)
            current_row = ws.max_row
            # Columns 1, 2, 3, 4, 6, 7, 8 need Kruti Dev
            # Indices (1-based): 1, 2, 3, 4, 6, 7, 8
            for col_idx in [1, 2, 3, 4, 6, 7, 8]:
                cell = ws.cell(row=current_row, column=col_idx)
                cell.font = krutidev_font
            
        wb.save(excel_path)
        print(f"Successfully created {excel_path} with {len(data)} rows.")
        
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    main()
