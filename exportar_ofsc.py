import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout, expect

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env", override=True)

OFSC_URL = "https://entelperu.etadirect.com/"
OFSC_USER = os.environ.get("OFSC_USER", "").strip()
OFSC_PASS = os.environ.get("OFSC_PASS", "").strip()
OFSC_BUCKET = os.environ.get("OFSC_BUCKET", "Entel Perú").strip()

if not OFSC_USER or not OFSC_PASS:
    raise RuntimeError("Falta OFSC_USER o OFSC_PASS en el archivo .env (revisa que esté guardado con Ctrl+S).")

ONEDRIVE_DEST = Path(
    os.environ.get(
        "OFSC_ONEDRIVE_FILE",
        str(BASE_DIR / "ENTEL_PERU_actual.xlsx"),
    )
)
BACKUP_DIR = Path(
    os.environ.get(
        "OFSC_BACKUP_DIR",
        str(BASE_DIR / "historico"),
    )
)


def atomic_replace_with_backup(downloaded_path: Path, dest: Path, backup_dir: Path) -> None:
    if not downloaded_path.exists() or downloaded_path.stat().st_size == 0:
        raise RuntimeError("La descarga llegó vacía o no existe.")

    dest.parent.mkdir(parents=True, exist_ok=True)
    backup_dir.mkdir(parents=True, exist_ok=True)

    prefix = OFSC_BUCKET.replace(" ", "_")
    daily_backup = backup_dir / f"{prefix}_{datetime.now():%Y-%m-%d}{downloaded_path.suffix}"
    if not daily_backup.exists():
        shutil.copy2(downloaded_path, daily_backup)

    tmp_dest = dest.parent / f".tmp_{dest.name}"
    shutil.copy2(downloaded_path, tmp_dest)
    os.replace(tmp_dest, dest)


def fill_login_credentials(page) -> None:
    password_input = page.locator('input[type="password"]:visible').first
    password_input.wait_for(state="visible", timeout=30000)

    user_input = page.locator(
        'input:visible:not([type="password"]):not([type="hidden"])'
        ':not([name*="org"]):not([id*="org"])'
    ).first
    user_input.wait_for(state="visible", timeout=15000)

    user_input.click()
    user_input.fill(OFSC_USER)

    password_input.click()
    password_input.fill(OFSC_PASS)


def handle_session_limit_if_present(page) -> bool:
    """Si aparece el aviso de sesiones máximas, marca 'Suprimir...' y vuelve a pulsar Iniciar."""
    suppress_checkbox = page.locator('input[type="checkbox"]:visible').first
    session_msg = page.get_by_text("máximo de sesiones", exact=False)

    try:
        has_msg = session_msg.is_visible(timeout=2500)
    except PlaywrightTimeout:
        has_msg = False

    try:
        has_chk = suppress_checkbox.is_visible(timeout=1500)
    except PlaywrightTimeout:
        has_chk = False

    if not (has_msg or has_chk):
        return False

    if has_chk and not suppress_checkbox.is_checked():
        suppress_checkbox.check()

    fill_login_credentials(page)

    btn_iniciar = page.get_by_role("button", name="Iniciar")
    expect(btn_iniciar).to_be_enabled(timeout=15000)
    btn_iniciar.click()
    return True


def aplicar_jerarquicamente(page) -> None:
    """Abre Ver, activa 'Aplicar jerárquicamente' y pulsa Aplicar."""
    btn_ver = page.get_by_role("button", name="Ver")
    if btn_ver.count() > 0:
        btn_ver.first.click()
    else:
        page.locator('button[title*="Ver"], button[aria-label*="Ver"]').first.click()

    chk_jerarquia = page.get_by_label("Aplicar jerárquicamente", exact=False)
    if chk_jerarquia.count() == 0:
        chk_jerarquia = page.locator('input[type="checkbox"]:visible').first
    chk_jerarquia.wait_for(state="visible", timeout=10000)

    if not chk_jerarquia.is_checked():
        chk_jerarquia.check()

    btn_aplicar = page.get_by_role("button", name="Aplicar")
    btn_aplicar.wait_for(state="visible", timeout=10000)
    btn_aplicar.click()
    page.wait_for_load_state("networkidle", timeout=20000)


def seleccionar_bucket_raiz(page, bucket_name: str) -> None:
    bucket = page.get_by_text(bucket_name, exact=False).locator("visible=true").first
    bucket.wait_for(state="visible", timeout=20000)
    bucket.scroll_into_view_if_needed()
    bucket.click()


def exportar_ofsc() -> None:
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)

        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=os.getenv("OFSC_HEADLESS", "false").lower() == "true"
            )
            context = browser.new_context(
            accept_downloads=True,
            timezone_id="America/Lima"
            )
            page = context.new_page()
            page.set_default_timeout(25000)

            try:
                page.goto(OFSC_URL, wait_until="domcontentloaded")

                fill_login_credentials(page)
                btn_iniciar = page.get_by_role("button", name="Iniciar")
                expect(btn_iniciar).to_be_enabled(timeout=15000)
                btn_iniciar.click()

                consola = page.locator('[data-ofsc-role="page-title-text"]').first
                for _ in range(2):
                    try:
                        consola.wait_for(state="visible", timeout=8000)
                        break
                    except PlaywrightTimeout:
                        if not handle_session_limit_if_present(page):
                            consola.wait_for(state="visible", timeout=35000)
                            break

                aplicar_jerarquicamente(page)
                seleccionar_bucket_raiz(page, OFSC_BUCKET)

                page.get_by_role("button", name="Acciones").click()
                export_item = page.get_by_role("menuitem", name="Exportar")
                if export_item.count() == 0:
                    export_item = (
                        page.locator("li, a, button, div")
                        .filter(has_text="Exportar")
                        .locator("visible=true")
                        .last
                    )

                with page.expect_download(timeout=120000) as download_info:
                    export_item.click()

                download = download_info.value
                final_ext = Path(download.suggested_filename).suffix or ".xlsx"
                staged_file = tmp_path / f"ofsc_download{final_ext}"
                download.save_as(str(staged_file))

                target_file = ONEDRIVE_DEST.with_suffix(final_ext)
                atomic_replace_with_backup(staged_file, target_file, BACKUP_DIR)
                print(f"OK -> Actualizado {target_file} ({target_file.stat().st_size} bytes)")
            finally:
                browser.close()


if __name__ == "__main__":
    exportar_ofsc()