#!/usr/bin/env python3
"""Gera o index.html do Validador de mix.

Sem argumentos: gera a versão vazia (sem dados); a base é carregada no navegador
pelo botão "Atualizar base".
Com planilhas: embute a base dentro do HTML.

  python build.py
  python build.py --quant quant.xlsx --nao-alim nao_alimentar.xlsx

Requer: pandas e openpyxl (apenas ao embutir planilhas).
"""
import argparse, base64, gzip, hashlib, json, pathlib, re, time

ROOT = pathlib.Path(__file__).parent
SRC = ROOT / "src"


def vazio(name):
    return dict(name=name, stores=[], clusters=[], cod=[], desc=[], dept=[], dDept=[], cat=[], dCat=[],
                sub=[], dSub=[], saz=[], dSaz=[], mat=[])


def base(path, sheet, name):
    import pandas as pd
    hdr = pd.read_excel(path, sheet_name=sheet, header=None, nrows=2)
    d = pd.read_excel(path, sheet_name=sheet, header=None, skiprows=2)
    # Layout: linha 1 = cluster, linha 2 = cabeçalhos e nº das lojas; colunas fixas:
    # 0 Departamento, 1 Categoria, 2 Subcategoria, 5 COD_PRODUTO, 6 DSC_PRODUTO, 8 SAZONALIDADE
    nomes = [str(x).strip().upper() for x in hdr.iloc[1]]
    off = max(i for i, n in enumerate(nomes) if n == "SAZONALIDADE") + 1
    cols = [i for i in range(off, hdr.shape[1]) if re.fullmatch(r"\d{1,4}(\.0+)?", str(hdr.iloc[1, i]).strip())]
    stores = [int(float(hdr.iloc[1, i])) for i in cols]
    clusters = [re.sub(r"_\d+$", "", str(hdr.iloc[0, i])) for i in cols]

    def enc(col):
        vals = d.iloc[:, col].fillna("").astype(str).str.strip()
        dic = sorted(vals.unique())
        m = {v: i for i, v in enumerate(dic)}
        return dic, [m[v] for v in vals]

    dDept, dept = enc(0); dCat, cat = enc(1); dSub, sub = enc(2); dSaz, saz = enc(8)
    mat = ["".join("1" if str(x).strip() in ("1", "1.0") else "0" for x in d.iloc[:, i]) for i in cols]
    return dict(name=name, stores=stores, clusters=clusters, cod=[int(x) for x in d.iloc[:, 5]],
                desc=d.iloc[:, 6].astype(str).tolist(), dept=dept, dDept=dDept, cat=cat, dCat=dCat,
                sub=sub, dSub=dSub, saz=saz, dSaz=dSaz, mat=mat)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--quant"); ap.add_argument("--nao-alim")
    a = ap.parse_args()
    q = base(a.quant, 0, "Quant") if a.quant else vazio("Quant")
    n = base(a.nao_alim, 0, "Não alimentar") if a.nao_alim else vazio("Não alimentar")
    payload = {"built": int(time.time() * 1000), "bases": [q, n]}
    b64 = base64.b64encode(gzip.compress(json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode(), 9)).decode()
    css = (SRC / "style.css").read_text(encoding="utf-8")
    js = (SRC / "app.js").read_text(encoding="utf-8")
    body = (SRC / "shell_body.html").read_text(encoding="utf-8")
    h = lambda s: "sha256-" + base64.b64encode(hashlib.sha256(s.encode()).digest()).decode()
    html = f'''<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src '{h(js)}'; style-src '{h(css)}'; base-uri 'none'; form-action 'none'; object-src 'none'">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Validador de mix | Lojas novas</title>
<style>{css}</style></head><body>
{body}
<script type="application/octet-stream" id="dados">{b64}</script>
<script>{js}</script></body></html>'''
    (ROOT / "index.html").write_text(html, encoding="utf-8")
    print("index.html gerado:", len(html), "bytes")


if __name__ == "__main__":
    main()
