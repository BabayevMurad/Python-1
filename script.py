import string

from docx import Document

document = Document('data.docx')

content = document.paragraphs

words = content[0].text

words = words.lower()

letters = ['.', '??', ';', '!!!']

for l in letters:

    words = words.split(f'{l} ')

    for i in range(len(words)):
        list_word = list(words[i])
        list_word[0] = list_word[0].upper()
        words[i] = ''.join(list_word)

    words = f'{l} '.join(words)

document.paragraphs[0].text = words

document.save('data.docx')
