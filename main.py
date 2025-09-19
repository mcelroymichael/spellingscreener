# imports
import openpyxl
from pathlib import Path
import time

# word list
wordList = (
    'cap', 'chip', 'shut', 'tent', 'grain', 'broke', 'slice', 'trudge', 'flight', 'dropping', 'gnaw', 'curved', 'fewer',
    'babies', 'matched', 'known', 'pattern', 'staples', 'radar', 'except', 'treasure', 'organization', 'questionable',
    'obedient', 'resident')

# index dictionary
columns = {'0': 'G', '1': 'H', '2': 'I', '3': 'J', '4': 'K', '5': 'L', '6': 'M', '7': 'N', '8': 'O', '9': 'P',
           '10': 'Q', '11': 'R', '12': 'S', '13': 'T', '14': 'U', '15': 'V', '16': 'W', '17': 'X', '18': 'Y', '19': 'Z',
           '20': 'AA', '21': 'AB', '22': 'AC', '23': 'AD', '24': 'AE'}


# column letter function
def collet(index):
    col = columns[str(index)]
    return col


# dictionaries per word
checknames = {'sV': 'Short Vowel', 'b': 'Blend', 'dT': 'Digraph/Trigraph', 'lV': 'Long Vowel', 'oV': 'Other Vowel',
              'cC': 'Complex Consonant', 'i': 'Inflection', 'sJ': 'Syllable Juncture', 'uS': 'Unaccented Syllable',
              'dS': 'Derivational Suffix', 'r': 'Root/Base Word'}

wordrules = {'cap': {'sV': 'a'},
             'chip': {'sV': 'i', 'dT': 'ch'},
             'shut': {'sV': 'u', 'dT': 'sh'},
             'tent': {'sV': 'e', 'b': 'nt'},
             'grain': {'b': 'gr', 'lV': 'ai'},
             'broke': {'b': 'br', 'lV': 'mano_e'},
             'slice': {'b': 'sl', 'lV': 'mani_e', 'cC': 'manc(e)'},
             'trudge': {'b': 'tr', 'dT': 'dge'},
             'flight': {'b': 'fl', 'lV': 'igh'},
             'dropping': {'sV': 'o', 'b': 'dr', 'i': 'ing', 'sJ': 'manpp'},
             'gnaw': {'oV': 'aw', 'cC': 'gn'},
             'curved': {'oV': 'ur', 'i': 'ed'},
             'fewer': {'oV': 'ew', 'i': 'er'},
             'babies': {'i': 'es', 'sJ': 'manb'},
             'matched': {'dT': 'tch', 'i': 'ed'},
             'known': {'lV': 'ow', 'cC': 'kn'},
             'pattern': {'oV': 'er', 'sJ': 'mantt'},
             'staples': {'dT': 'st', 'i': 'mans', 'sJ': 'manp', 'uS': 'ple'},
             'radar': {'oV': 'ar', 'sJ': 'mand'},
             'except': {'b': 'pt', 'uS': 'ex'},
             'treasure': {'b': 'tr', 'oV': 'ea', 'uS': 'sure'},
             'organization': {'oV': 'or', 'dS': 'tion', 'r': 'organiz'},
             'questionable': {'dS': 'able', 'r': 'question'},
             'obedient': {'dS': 'ent', 'r': 'obe'},
             'resident': {'uS': 'i', 'dS': 'ent', 'r': 'resid'}
             }


# check function

def checkfun(check, word, numright, wordtocheck):
    rule = wordrules.get(word, {}).get(check)
    wordtocheck = wordtocheck.lower()
    if rule is None:
        return numright
    if 'man' in rule:
        rule = rule.replace('man', '')
        question = input('Does "' + wordtocheck + '" contain ' + checknames.get(check, 'Error') + ': ' + rule + '? ('
                                                                                                                'y/n)'
                                                                                                                '   ')
        time.sleep(.1)
        if question == 'y':
            numright = numright + 1
            return numright
        else:
            return numright
    if rule in wordtocheck:
        numright = numright + 1
    return numright


# misc vars
correct = 0
total = 0
# initiate Excel file
wbObjAns = openpyxl.load_workbook(Path('data.xlsx'))
ansSheet = wbObjAns.active
if Path('results.xlsx').exists():
    wbObjRes = openpyxl.load_workbook(Path('results.xlsx'))
else:
    wbObjRes = openpyxl.load_workbook(Path('resultstemplate.xlsx'))
resSheet = wbObjRes.active
# how many students check
colEmpty = False
rowOn = 2
studentnum = 0
while not colEmpty:
    if ansSheet['D' + str(rowOn)].value is None:
        colEmpty = True
        break
    else:
        studentnum = studentnum + 1

        resSheet.cell(row=1, column=rowOn).value = ansSheet['D' + str(rowOn)].value.capitalize() + ' ' + ansSheet[
            'E' + str(rowOn)].value.capitalize()
        rowOn = rowOn + 1
print(str(studentnum) + ' students')
# correct word check
rowToCheck = input('What student to start on? (1 is default)')
if rowToCheck == '':
    rowToCheck = 1
rowToCheck = int(rowToCheck) + 1
for stu in range(studentnum):
    print('------------------Student #'+str(rowToCheck-1)+' / Row #'+str(rowToCheck)+'------------------')
    for i in range(len(wordList)):
        if ansSheet[collet(i) + str(rowToCheck)].value.lower() == wordList[i]:
            correct = correct + 1
    resSheet.cell(row=2, column=rowToCheck).value = correct
    total = total + correct
    correct = 0

    for i in range(len(wordList)):
        correct = checkfun('sV', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=3, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('b', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=4, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('dT', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=5, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('lV', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=6, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('oV', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=7, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('cC', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=8, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('i', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=9, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('sJ', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=10, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('uS', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=11, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('dS', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=12, column=rowToCheck).value = correct
    total = total + correct
    correct = 0
    for i in range(len(wordList)):
        correct = checkfun('r', wordList[i], correct, ansSheet[collet(i) + str(rowToCheck)].value.lower())
    resSheet.cell(row=13, column=rowToCheck).value = correct
    total = total + correct

    # keep at bottom

    resSheet.cell(row=14, column=rowToCheck).value = total
    total = 0
    correct = 0
    wbObjRes.save('results.xlsx')
    rowToCheck = rowToCheck + 1

# keep at bottom
wbObjRes.save('results.xlsx')
