import sys, csv, io
inp = io.TextIOWrapper(sys.stdin.buffer, encoding='latin-1', newline='')
out = csv.writer(sys.stdout, delimiter=';')
CN = {'4771701','4771702','4771703'}
for r in csv.reader(inp, delimiter=';', quotechar='"'):
    if len(r) < 30 or r[19] != 'PI' or r[5] != '02': continue
    sec = set(r[12].split(',')) if r[12] else set()
    if r[11] in CN or sec & CN:
        out.writerow(r)
