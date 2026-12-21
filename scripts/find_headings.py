with open(r'D:\DT013_ABAC_API\docs\tyag018_extracted.txt', 'r', encoding='utf-8') as f:
    text = f.read()

pages = text.split('--- PAGE ')

for i in range(1, len(pages)):
    p = pages[i]
    lines = [l.strip() for l in p.split('\n') if l.strip()]
    print(f'Page {i}: {len(lines)} lines')
    # print short lines that might be headings
    for line in lines:
        if 3 < len(line) < 60 and not line.endswith('.') and not line.startswith(('1', '2', '3', '4', '5', '6', '7', '8', '9', 'http', '[', '(', 'Figure', 'Table')):
            print(f'   [P{i}] {line}')
