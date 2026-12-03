import sys, csv, io
keys = set(open(sys.argv[1]).read().split())
inp = io.TextIOWrapper(sys.stdin.buffer, encoding='latin-1', newline='')
out = csv.writer(sys.stdout, delimiter=';')
for r in csv.reader(inp, delimiter=';', quotechar='"'):
    if r and r[0] in keys: out.writerow(r)
