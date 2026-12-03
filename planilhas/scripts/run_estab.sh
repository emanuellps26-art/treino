#!/bin/bash
S=/tmp/claude-0/-home-user-treino/05c74fdb-7354-5fe0-a4ae-9eedff99d832/scratchpad
T=${RFB_SHARE_TOKEN:?defina RFB_SHARE_TOKEN}; B=https://arquivos.receitafederal.gov.br/public.php/webdav/Dados/Cadastros/CNPJ/2026-11
for i in 0 1 2 3 4 5 6 7 8 9; do
 ( for a in 1 2 3 4; do curl -sS --fail -m 3000 -u "$T:" "$B/Estabelecimentos$i.zip" | funzip | python3 -I $S/scripts/filtra_estab.py > $S/data/est$i.csv && [ -s $S/data/est$i.csv ] && break; sleep 10; done; echo "est$i done $(wc -l < $S/data/est$i.csv)" ) &
done
curl -sS --fail -u "$T:" "$B/Municipios.zip" -o $S/data/mun.zip
wait
