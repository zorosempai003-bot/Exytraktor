import re
import time
import traceback
from pathlib import Path

import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options


# ==========================
# CONFIGURACIÓN RÁPIDA
# ==========================

MAX_PAGES = 58
BUSINESSES_PER_PAGE = 100

# Velocidad
PROFILE_WAIT = 0.2      # Si repite datos, sube a 1.2
PAGE_WAIT = 0.7         # Espera al cambiar página
SAVE_EVERY_PAGES = 100   # Guarda cada página. Para más rápido pon 5.

desktop = Path.home() / "Desktop"
if not desktop.exists():
    desktop = Path.home() / "OneDrive" / "Desktop"
if not desktop.exists():
    desktop = Path.cwd()

OUTPUT_FILE = str(desktop / "infofree_business_profiles.xlsx")

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}")


print("Excel se guardará en:", OUTPUT_FILE)


def clean_text(text):
    if not text:
        return ""
    return " ".join(text.replace("\n", " ").replace("\t", " ").split())


# ==========================
# PÁGINA ACTUAL
# ==========================

def get_page_numbers(driver):
    try:
        text = driver.find_element(By.TAG_NAME, "body").text
        m = re.search(r"Page\s+(\d+)\s+of\s+(\d+)", text, re.IGNORECASE)
        if m:
            return int(m.group(1)), int(m.group(2))
    except:
        pass

    return None, None


# ==========================
# CLICK RÁPIDO POR ÍNDICE
# ==========================

def click_business_by_index(driver, index):
    """
    Click directo al negocio número index de la página.
    No busca botones. No cuenta filas. Asume 25 negocios por página.
    """

    script = """
    const index = arguments[0];

    function visible(el) {
        const r = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return r.width > 20 &&
               r.height > 10 &&
               style.display !== 'none' &&
               style.visibility !== 'hidden';
    }

    let rows = Array.from(document.querySelectorAll('table tbody tr, tr'))
        .filter(row => {
            const text = (row.innerText || '').trim();
            if (!visible(row)) return false;
            if (text.length < 8) return false;
            if (text.includes('Business Profile')) return false;
            if (text.toLowerCase().includes('company') && text.toLowerCase().includes('contact')) return false;
            if (text.toLowerCase().includes('page ') && text.toLowerCase().includes(' of ')) return false;
            return true;
        });

    // Quitar duplicados por texto
    const seen = new Set();
    rows = rows.filter(row => {
        const key = (row.innerText || '').trim().slice(0, 200);
        if (seen.has(key)) return false;
        seen.add(key);
        return true;
    });

    if (index >= rows.length) {
        return {
            ok: false,
            error: 'No existe esa fila',
            rowsFound: rows.length
        };
    }

    const row = rows[index];

    let cells = Array.from(row.querySelectorAll('td, [role="gridcell"], div[class*="cell"]'))
        .filter(c => (c.innerText || '').trim().length > 0);

    if (cells.length === 0) {
        cells = Array.from(row.children)
            .filter(c => (c.innerText || '').trim().length > 0);
    }

    const values = cells.map(c => (c.innerText || '').trim().replace(/\\s+/g, ' '));

    let company = values[0] || '';
    let contact = values[1] || '';
    let address = values[2] || '';
    let city = values[3] || '';
    let state = values[4] || '';
    let zip = values[5] || '';

    let clickable = null;

    // Preferir link dentro de la primera celda útil
    for (const cell of cells) {
        const links = Array.from(cell.querySelectorAll('a'));
        for (const a of links) {
            const txt = (a.innerText || '').trim();
            if (txt.length > 1) {
                clickable = a;
                break;
            }
        }
        if (clickable) break;
    }

    // Si no hay link, usar la primera celda útil
    if (!clickable && cells.length > 0) {
        clickable = cells[0];
    }

    if (!clickable) {
        clickable = row;
    }

    clickable.scrollIntoView({block: 'center', inline: 'center'});
    clickable.click();

    return {
        ok: true,
        rowsFound: rows.length,
        company: company,
        contact_name: contact,
        address: address,
        city: city,
        state: state,
        zip_code: zip,
        row_text: values.join(' | ')
    };
    """

    return driver.execute_script(script, index)


# ==========================
# EXTRAER BUSINESS PROFILE
# ==========================

def get_business_profile_text(driver):
    script = """
    function visible(el) {
        const r = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return r.width > 80 &&
               r.height > 60 &&
               style.display !== 'none' &&
               style.visibility !== 'hidden';
    }

    const vw = window.innerWidth;

    const elements = Array.from(document.querySelectorAll('div, section, aside, article'));

    let candidates = elements
        .filter(e => {
            const text = e.innerText || '';
            if (!visible(e)) return false;
            if (text.length < 50) return false;

            const r = e.getBoundingClientRect();

            // Preferimos panel derecho
            if (r.x < vw * 0.35) return false;

            return text.includes('Business Profile') ||
                   text.includes('Phone') ||
                   text.includes('Email') ||
                   text.includes('Website');
        })
        .map(e => {
            const text = e.innerText || '';
            let score = 0;

            if (text.includes('Business Profile')) score += 20;
            if (text.includes('Phone')) score += 5;
            if (text.includes('Email')) score += 5;
            if (text.includes('Website')) score += 5;
            if (text.length < 4000) score += 5;

            return {
                text: text,
                score: score,
                len: text.length
            };
        });

    candidates.sort((a, b) => b.score - a.score || a.len - b.len);

    if (candidates.length > 0) {
        return candidates[0].text;
    }

    return '';
    """

    try:
        return clean_text(driver.execute_script(script))
    except:
        return ""


def get_profile_links(driver):
    script = """
    function visible(el) {
        const r = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return r.width > 80 &&
               r.height > 60 &&
               style.display !== 'none' &&
               style.visibility !== 'hidden';
    }

    const vw = window.innerWidth;

    const panels = Array.from(document.querySelectorAll('div, section, aside, article'))
        .filter(e => {
            const text = e.innerText || '';
            const r = e.getBoundingClientRect();

            if (!visible(e)) return false;
            if (r.x < vw * 0.35) return false;

            return text.includes('Business Profile') ||
                   text.includes('Phone') ||
                   text.includes('Email') ||
                   text.includes('Website');
        });

    let panel = panels[0] || document.body;

    return Array.from(panel.querySelectorAll('a')).map(a => {
        return {
            text: a.innerText || '',
            href: a.href || ''
        };
    });
    """

    try:
        return driver.execute_script(script) or []
    except:
        return []


def extract_profile(driver):
    profile_text = get_business_profile_text(driver)

    emails = sorted(set(EMAIL_RE.findall(profile_text)))
    phones = sorted(set(PHONE_RE.findall(profile_text)))

    emails = [e for e in emails if "infofree" not in e.lower()]

    website = ""

    for link in get_profile_links(driver):
        href = clean_text(link.get("href", ""))
        text = clean_text(link.get("text", ""))

        if "infofree" in href.lower():
            continue

        if href.lower().startswith("mailto:"):
            email = href.replace("mailto:", "").split("?")[0]
            if "@" in email:
                emails.append(email)

        elif href.startswith("http"):
            website = href
            break

        elif text.startswith("www.") or ".com" in text.lower():
            website = text
            break

    emails = sorted(set(emails))
    phones = sorted(set(phones))

    return {
        "email": ", ".join(emails),
        "phone": ", ".join(phones),
        "website": website,
        "business_profile": profile_text[:2500]
    }


# ==========================
# GUARDAR EXCEL
# ==========================

def save_excel(records):
    if not records:
        print("No hay datos para guardar todavía.")
        return

    df = pd.DataFrame(records)

    df = df.drop_duplicates(
        subset=["company", "contact_name", "address", "city", "state", "zip_code"],
        keep="first"
    )

    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="All Results", index=False)

            df_email = df[df["email"].astype(str).str.contains("@", na=False)]
            df_email.to_excel(writer, sheet_name="With Emails Only", index=False)

        print(f"Excel guardado: {OUTPUT_FILE}")
        print(f"Total negocios guardados: {len(df)}")
        print(f"Total con email: {len(df_email)}")

    except PermissionError:
        backup = str(desktop / f"infofree_backup_{int(time.time())}.xlsx")

        with pd.ExcelWriter(backup, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="All Results", index=False)

            df_email = df[df["email"].astype(str).str.contains("@", na=False)]
            df_email.to_excel(writer, sheet_name="With Emails Only", index=False)

        print("El Excel principal está abierto.")
        print("Guardé backup en:", backup)


# ==========================
# NEXT PAGE
# ==========================

def click_next_page(driver):
    current, total = get_page_numbers(driver)

    if current and total:
        print(f"Infofree: Page {current} of {total}")

        if current >= total:
            return False

    old_current = current

    script = """
    function visible(el) {
        const r = el.getBoundingClientRect();
        const style = window.getComputedStyle(el);
        return r.width > 5 &&
               r.height > 5 &&
               style.display !== 'none' &&
               style.visibility !== 'hidden';
    }

    const all = Array.from(document.querySelectorAll('*'));

    let candidates = all.filter(e => {
        const txt = (e.innerText || '').trim().toLowerCase();
        const aria = (e.getAttribute('aria-label') || '').toLowerCase();
        const title = (e.getAttribute('title') || '').toLowerCase();
        const cls = (e.className || '').toString().toLowerCase();
        const id = (e.id || '').toLowerCase();

        if (!visible(e)) return false;
        if (txt.includes('previous') || txt.includes('prev')) return false;

        return txt === 'next' ||
               aria.includes('next') ||
               title.includes('next') ||
               cls.includes('next') ||
               id.includes('next') ||
               txt === '›' ||
               txt === '>';
    });

    if (candidates.length === 0) return false;

    let e = candidates[0];

    for (let i = 0; i < 8 && e; i++) {
        const tag = e.tagName ? e.tagName.toLowerCase() : '';
        const role = e.getAttribute ? e.getAttribute('role') : '';
        const href = e.getAttribute ? e.getAttribute('href') : '';
        const onclick = e.getAttribute ? e.getAttribute('onclick') : '';

        if (tag === 'a' || tag === 'button' || role === 'button' || href || onclick) {
            e.scrollIntoView({block: 'center'});
            e.click();
            return true;
        }

        e = e.parentElement;
    }

    candidates[0].scrollIntoView({block: 'center'});
    candidates[0].click();
    return true;
    """

    clicked = driver.execute_script(script)

    if not clicked:
        driver.save_screenshot("next_not_found.png")
        print("No encontré Next. Guardé next_not_found.png")
        return False

    time.sleep(PAGE_WAIT)

    new_current, _ = get_page_numbers(driver)

    if old_current and new_current and new_current <= old_current:
        print("Intenté Next, pero no cambió de página.")
        return False

    return True


# ==========================
# PROCESAR PÁGINA FIJA DE 25
# ==========================

def process_page(driver, page_number, records):
    current, total = get_page_numbers(driver)

    if current and total:
        print(f"\n========== Página {current} de {total} ==========")
    else:
        print(f"\n========== Página interna {page_number} ==========")

    for i in range(BUSINESSES_PER_PAGE):
        print(f"Procesando negocio {i + 1}/{BUSINESSES_PER_PAGE}...")

        try:
            old_profile = get_business_profile_text(driver)

            row_data = click_business_by_index(driver, i)

            if not row_data or not row_data.get("ok"):
                print("  No pude abrir fila:", i + 1)
                continue

            time.sleep(PROFILE_WAIT)

            new_profile = get_business_profile_text(driver)

            # Si el perfil no cambió, damos una mini espera extra
            if new_profile == old_profile:
                time.sleep(0.5)

            profile_data = extract_profile(driver)

            final = {
                "page": current if current else page_number,
                "position": i + 1,
                "company": row_data.get("company", ""),
                "contact_name": row_data.get("contact_name", ""),
                "address": row_data.get("address", ""),
                "city": row_data.get("city", ""),
                "state": row_data.get("state", ""),
                "zip_code": row_data.get("zip_code", ""),
                "row_text": row_data.get("row_text", ""),
                **profile_data
            }

            records.append(final)

            print("  Company:", final["company"])
            print("  Email:", final["email"] if final["email"] else "No encontrado")
            print("  Phone:", final["phone"] if final["phone"] else "No encontrado")

        except Exception as e:
            print("  Error:", e)
            continue

    return True


# ==========================
# MAIN
# ==========================

def main():
    options = Options()
    options.add_argument("--blink-settings=imagesEnabled=false")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-gpu")

    driver = webdriver.Chrome(options=options)
    driver.maximize_window()

    records = []

    try:
        driver.get("https://new.infofree.com/")

        input(
            "\n1) Inicia sesión en Infofree.\n"
            "2) Haz la búsqueda de Accountants and CPAs.\n"
            "3) Ve a la PÁGINA 1 de resultados.\n"
            "4) Verifica que salgan los 25 negocios y el Business Profile a la derecha.\n"
            "5) Presiona ENTER aquí para comenzar...\n"
        )

        page_counter = 1

        while page_counter <= MAX_PAGES:
            process_page(driver, page_counter, records)

            if page_counter % SAVE_EVERY_PAGES == 0:
                save_excel(records)

            current, total = get_page_numbers(driver)

            if current and total and current >= total:
                print("Llegaste a la última página.")
                break

            print("\nPasando a la siguiente página...")

            moved = click_next_page(driver)

            if not moved:
                print("No pude pasar a la siguiente página. Terminando.")
                break

            page_counter += 1

        save_excel(records)
        print("\nProceso terminado.")

    except Exception:
        print("\nOCURRIÓ UN ERROR.")
        with open("error_infofree.txt", "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())

        print("Guardé el error en error_infofree.txt")

    finally:
        input("\nPresiona ENTER para cerrar Chrome...")
        driver.quit()


if __name__ == "__main__":
    main()