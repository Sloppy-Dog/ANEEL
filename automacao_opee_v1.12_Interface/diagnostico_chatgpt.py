"""
Diagnóstico da página do ChatGPT.

Mostra, a cada poucos segundos, os botões e links visíveis na aba do ChatGPT
(nome acessível, aria-label, data-testid e texto) e se os seletores usados
pelo worker_chatgpt.py estão encontrando o botão "Parar", o "Enviar" e os
botões "Baixar arquivo". Só imprime quando algo muda na tela.

Como usar:
  1. Abra o Edge com a porta 9222 (como de costume) e deixe uma aba no ChatGPT.
  2. Nessa aba, selecione o GPT, anexe os arquivos de um projeto e ENVIE à mão.
  3. Rode:   python diagnostico_chatgpt.py
  4. Deixe rodando até a resposta terminar e os botões de download aparecerem.
     Depois aperte Ctrl+C.
  5. O resultado também fica salvo em diagnostico_chatgpt.txt (mesma pasta).
"""
import re
import time
from datetime import datetime
from pathlib import Path

from playwright.sync_api import sync_playwright

INTERVALO_SEGUNDOS = 3
DURACAO_MAXIMA_MINUTOS = 15
ARQUIVO_SAIDA = Path(__file__).with_name("diagnostico_chatgpt.txt")

# Mesmos seletores usados hoje pelo worker_chatgpt.py
SELETOR_PARAR = 'button[data-testid="stop-button"], button[aria-label*="Parar"], button[aria-label*="Stop"]'
PADRAO_BAIXAR = re.compile(r"Baixar arquivo|Download file", re.IGNORECASE)

JS_LISTAR_ELEMENTOS = """
() => {
  const visivel = el => {
    const r = el.getBoundingClientRect();
    const s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
  };
  const limpa = t => (t || '').replace(/\\s+/g, ' ').trim().slice(0, 80);
  const itens = [];
  for (const el of document.querySelectorAll('button, a[href], [role="button"]')) {
    if (!visivel(el)) continue;
    itens.push({
      tag: el.tagName.toLowerCase(),
      aria: limpa(el.getAttribute('aria-label')),
      testid: limpa(el.getAttribute('data-testid')),
      texto: limpa(el.innerText),
      href: el.tagName === 'A' ? limpa(el.getAttribute('href')) : '',
      desabilitado: el.disabled === true || el.getAttribute('aria-disabled') === 'true',
    });
  }
  return itens;
}
"""


def registrar(linhas: list[str]):
    texto = "\n".join(linhas)
    print(texto)
    with ARQUIVO_SAIDA.open("a", encoding="utf-8") as f:
        f.write(texto + "\n")


def achar_aba_chatgpt(browser):
    abas = [p for ctx in browser.contexts for p in ctx.pages if "chatgpt.com" in (p.url or "")]
    return abas[-1] if abas else None


def main():
    ARQUIVO_SAIDA.write_text("", encoding="utf-8")
    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp("http://localhost:9222")
        page = achar_aba_chatgpt(browser)
        if page is None:
            print("[ERRO] Nenhuma aba do chatgpt.com aberta no Edge da porta 9222.")
            return
        registrar([f"[INFO] Aba encontrada: {page.url}", ""])

        ultimo_estado = None
        fim = time.monotonic() + DURACAO_MAXIMA_MINUTOS * 60
        try:
            while time.monotonic() < fim:
                try:
                    elementos = page.evaluate(JS_LISTAR_ELEMENTOS)
                    parar = page.locator(SELETOR_PARAR)
                    parar_visivel = parar.count() > 0 and parar.first.is_visible()
                    enviar = page.get_by_role("button", name="Enviar")
                    qtd_enviar = enviar.count()
                    qtd_baixar = page.get_by_role("button", name=PADRAO_BAIXAR).count()
                except Exception as e:
                    registrar([f"[AVISO] Falha ao ler a página: {e}"])
                    time.sleep(INTERVALO_SEGUNDOS)
                    continue

                estado = (parar_visivel, qtd_enviar, qtd_baixar, tuple(tuple(sorted(e.items())) for e in elementos))
                if estado != ultimo_estado:
                    ultimo_estado = estado
                    linhas = [
                        "=" * 90,
                        f"{datetime.now():%H:%M:%S}  Seletores do worker_chatgpt.py:",
                        f"   botão PARAR encontrado e visível ........ {'SIM' if parar_visivel else 'NÃO'}",
                        f"   botões 'Enviar' encontrados ............. {qtd_enviar}",
                        f"   botões 'Baixar arquivo' encontrados ..... {qtd_baixar}",
                        f"   Elementos clicáveis visíveis ({len(elementos)}):",
                    ]
                    for e in elementos:
                        partes = [e["tag"]]
                        if e["aria"]:
                            partes.append(f'aria-label="{e["aria"]}"')
                        if e["testid"]:
                            partes.append(f'data-testid="{e["testid"]}"')
                        if e["texto"]:
                            partes.append(f'texto="{e["texto"]}"')
                        if e["href"]:
                            partes.append(f'href="{e["href"]}"')
                        if e["desabilitado"]:
                            partes.append("(desabilitado)")
                        linhas.append("     - " + " | ".join(partes))
                    registrar(linhas)
                time.sleep(INTERVALO_SEGUNDOS)
        except KeyboardInterrupt:
            pass
        registrar(["", f"[FIM] Resultado salvo em: {ARQUIVO_SAIDA}"])


if __name__ == "__main__":
    main()
