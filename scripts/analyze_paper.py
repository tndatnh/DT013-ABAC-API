import re

with open(r'D:\DT013_ABAC_API\docs\tyag018_extracted.txt', 'r', encoding='utf-8') as f:
    text = f.read()

keywords = [
    'Abstract',
    'Introduction',
    'Background',
    'The PPT model',
    'Business Process Management',
    'Cybercrime and BPC',
    'Crime Script Analysis',
    'Situational Crime Prevention',
    'Research methodology',
    'Search strategies',
    'Review findings and gaps',
    'Article classification using the PPT model',
    'Gap 1',
    'Gap 2',
    'Cybercrime Prevention for Business Processes',
    'CP4BP',
    'Illustrative application cases',
    'Discussion',
    'Research opportunities',
    'Challenges',
    'Weaknesses and boundary conditions',
    'Limitations',
    'Concluding remarks'
]

for kw in keywords:
    matches = [m.start() for m in re.finditer(re.escape(kw), text, re.IGNORECASE)]
    print(f'{kw}: found {len(matches)} times, first at {matches[0] if matches else -1}')
