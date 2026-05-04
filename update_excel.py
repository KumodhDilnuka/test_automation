import openpyxl
import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

file_path = r'D:\Y3S2\IT Project Management\playwirght\test_automation\Assignment 1 - Test cases.xlsx'
wb = openpyxl.load_workbook(file_path)
ws = wb[' Test cases']

english_words = ['film', 'bus', 'zoom', 'meeting', 'email', 'call', 'help', 'campus', 'computer', 'phone']
request_words = ['karanna', 'yamu', 'enna', 'balamuda', 'vemu', 'denna', 'kanna']
question_words = ['monawada', 'koheda', 'mokakda', 'puluwanda', 'kawda', 'ai', 'kamatida']

def analyze_input(inp):
    inp_lower = str(inp).lower()
    
    types = []
    rationales = []
    
    # 1. Punctuation
    found_punct = [p for p in ['?', '!', '.', ','] if p in inp]
    if found_punct:
        types.append('Inputs with punctuation marks')
        rationales.append(f"It uses punctuation such as {', '.join(found_punct)}")
        
    # 2. Questions
    if '?' in inp or any(w in inp_lower for w in question_words):
        if 'Question forms' not in types:
            types.append('Question forms')
            rationales.append('It is formatted as a question')
        
    # 3. Requests
    if any(w in inp_lower for w in request_words):
        types.append('Requests')
        rationales.append('It includes a request or command word')
        
    # 4. English Phrases
    found_en = [w for w in english_words if w in inp_lower]
    if found_en:
        types.append('Multi-Word English Phrases in Singlish')
        rationales.append(f"It contains English loanwords like '{found_en[0]}'")
        
    # 5. Romanization Variant (Default or if matched specific words)
    if not types or 'api' in inp_lower or 'oya' in inp_lower or 'mama' in inp_lower:
        if 'Romanization / Spelling Variant' not in types:
            types.append('Romanization / Spelling Variant')
            rationales.append('It tests specific Romanization spelling variants')
            
    # Fallback if empty
    if not types:
        types.append('Romanization / Spelling Variant')
        rationales.append('It tests basic Romanization mapping')

    # Construct final strings
    final_type = ', '.join(types)
    # Join rationales cleanly
    rationale_str = ' and '.join(r.lower() if i > 0 else r for i, r in enumerate(rationales)) + '.'
    final_evidence_rationale = f'Evidence: "{str(inp)}"\nRationale: {rationale_str}'
    
    return final_type, final_evidence_rationale

updated_count = 0
for r in range(2, ws.max_row + 1):
    inp = ws.cell(row=r, column=3).value
    
    if inp and str(inp).strip():
        input_type, evidence_rationale = analyze_input(inp)
        
        ws.cell(row=r, column=7).value = evidence_rationale
        ws.cell(row=r, column=8).value = input_type
        
        ws.cell(row=r, column=7).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='center')
        ws.cell(row=r, column=8).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='center')
        ws.row_dimensions[r].height = 60
        
        updated_count += 1

ws.column_dimensions['G'].width = 50
ws.column_dimensions['H'].width = 35

wb.save(file_path)
print(f'Successfully updated columns 7 and 8 with new format for {updated_count} test cases!')

# Verify the first few
print('\nVerification (first 3 rows):')
for r in range(2, 5):
    tc = ws.cell(row=r, column=1).value
    rationale = ws.cell(row=r, column=7).value
    inp_type = ws.cell(row=r, column=8).value
    print(f'{tc}: \nType: {inp_type}\n{rationale}\n---')
