# -*- coding: utf-8 -*-
"""
Robot que abre la página de cupos de la UdeA como lo haría una persona
(elige facultad, programa y semestre, y pulsa "Enviar").

Lo llama app.py; no hace falta ejecutarlo a mano. Comandos:
  python sincronizador.py programas 40 25
  python sincronizador.py descargar CARPETA 40:123 25:456 [--semestre 20271]
Opcional en ambos: --url OTRA_DIRECCION
"""
import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

URL = "https://ayudame2.udea.edu.co/php_mares/do.php?app=pub_cuposprog"

JS_FACULTADES_LISTAS = ("() => {const s=document.querySelector('select[name=Facultad]');"
                        "return !!s && s.options.length>1}")
JS_PROGRAMAS_LISTOS = ("() => {const s=document.querySelector('select[name=Programa]');"
                       "return !!s && s.options.length>1}")
JS_LISTO_PARA_ENVIAR = """() => {
  const extra=[...document.querySelectorAll('select')].filter(s=>!['Facultad','Programa'].includes(s.name));
  const b=document.querySelector('input[name=cmdEnviar]');
  return extra.some(s=>s.options.length>1) || (!!b && !b.disabled);
}"""
JS_ENVIAR_HABILITADO = ("() => {const b=document.querySelector('input[name=cmdEnviar]');"
                        "return !!b && !b.disabled}")
JS_SELECTS_EXTRA = """() => [...document.querySelectorAll('select')]
  .map((s,i)=>({i, name:s.name, opts:[...s.options].map(o=>[o.value,o.textContent.trim()])}))
  .filter(x=>!['Facultad','Programa'].includes(x.name))"""


def log(*a):
    print(*a, flush=True)


def reales(opciones):
    """Quita los textos de relleno ('Seleccione....', '....')."""
    return [(v, t) for v, t in opciones
            if v not in ("", "0") and not t.lower().startswith(("seleccione", "...."))]


def nueva_pagina(ctx, url):
    page = ctx.new_page()
    page.set_default_timeout(30000)

    def filtro(ruta):
        r = ruta.request
        if r.resource_type in ("image", "font", "stylesheet", "media") or "google" in r.url:
            ruta.abort()
        else:
            ruta.continue_()

    page.route("**/*", filtro)
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_function(JS_FACULTADES_LISTAS, timeout=30000)
    return page


def elegir_facultad(page, fac):
    page.select_option('select[name="Facultad"]', value=str(fac))
    page.wait_for_function(JS_PROGRAMAS_LISTOS, timeout=25000)


def escoger_semestre(ops, deseado):
    if deseado:
        for v, t in ops:
            if deseado in (v, t) or deseado in v or deseado in t:
                return v, t
        log(f"AVISO semestre '{deseado}' no existe; se usa el más reciente.")
    return max(ops, key=lambda o: int(re.sub(r"\D", "", o[0]) or 0))


def listar_programas(ctx, url, facultades):
    res = []
    for fac in facultades:
        try:
            page = nueva_pagina(ctx, url)
            nombre_fac = dict(page.eval_on_selector(
                'select[name="Facultad"]',
                "s=>[...s.options].map(o=>[o.value,o.textContent.trim()])")).get(str(fac), str(fac))
            elegir_facultad(page, fac)
            ops = page.eval_on_selector(
                'select[name="Programa"]',
                "s=>[...s.options].map(o=>[o.value,o.textContent.trim()])")
            for v, t in reales(ops):
                res.append({"fac": str(fac), "fac_nombre": nombre_fac, "prog": v, "prog_nombre": t})
            page.close()
        except Exception as e:  # noqa: BLE001
            log(f"ERR facultad {fac}: {str(e).splitlines()[0]}")
    return res


def descargar_programa(ctx, url, fac, prog, semestre):
    page = nueva_pagina(ctx, url)
    try:
        elegir_facultad(page, fac)
        page.select_option('select[name="Programa"]', value=str(prog))
        page.wait_for_function(JS_LISTO_PARA_ENVIAR, timeout=25000)
        usado = ""
        for x in page.evaluate(JS_SELECTS_EXTRA):
            ops = reales(x["opts"])
            if not ops:
                continue
            v, t = escoger_semestre(ops, semestre)
            page.locator("select").nth(x["i"]).select_option(value=v)
            usado = t or v
        page.wait_for_function(JS_ENVIAR_HABILITADO, timeout=15000)
        antes = len(ctx.pages)
        try:
            with page.expect_navigation(wait_until="domcontentloaded", timeout=45000):
                page.click('input[name="cmdEnviar"]')
        except PWTimeout:
            pass  # puede que los resultados se abran en otra ventana
        destino = ctx.pages[-1] if len(ctx.pages) > antes else page
        destino.wait_for_load_state("load", timeout=45000)
        return destino.content(), usado
    finally:
        for p in list(ctx.pages):
            try:
                p.close()
            except Exception:  # noqa: BLE001
                pass


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("comando", choices=["programas", "descargar"])
    ap.add_argument("args", nargs="*")
    ap.add_argument("--semestre", default="")
    ap.add_argument("--url", default=os.environ.get("MARES_URL", URL))
    a = ap.parse_args()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        ctx = browser.new_context(locale="es-CO")
        try:
            if a.comando == "programas":
                print("JSON " + json.dumps(listar_programas(ctx, a.url, a.args), ensure_ascii=False), flush=True)
            else:
                carpeta = Path(a.args[0])
                carpeta.mkdir(parents=True, exist_ok=True)
                pares = [x.split(":", 1) for x in a.args[1:]]
                meta = []
                for n, (fac, prog) in enumerate(pares, 1):
                    log(f"PROG {n}/{len(pares)} facultad {fac} programa {prog}")
                    for intento in (1, 2):
                        try:
                            html, sem = descargar_programa(ctx, a.url, fac, prog, a.semestre)
                            archivo = carpeta / f"{n:03d}.html"
                            archivo.write_text(html, encoding="utf-8")
                            meta.append({"archivo": archivo.name, "fac": fac, "prog": prog, "semestre": sem})
                            break
                        except Exception as e:  # noqa: BLE001
                            if intento == 2:
                                log(f"ERR {fac}:{prog} {str(e).splitlines()[0]}")
                    time.sleep(0.5)
                (carpeta / "meta.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
                log(f"FIN {len(meta)}/{len(pares)}")
        finally:
            browser.close()


if __name__ == "__main__":
    try:
        main()
    except Exception as e:  # noqa: BLE001
        log(f"ERR {e}")
        sys.exit(1)
